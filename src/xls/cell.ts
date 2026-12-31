import type { FormulaSheets } from "./formula-links.js"
/**
 * BIFF8 Worksheet 서브스트림의 셀 레코드 → RawCell 변환.
 *
 * 처리 대상: Number, RK, MulRk, LabelSst, BoolErr, Formula(+String), Label, RString, Blank, MulBlank, MergeCells
 * 무시: Row 메타, GUTS, Header/Footer, Window 등
 *
 * 참조: docs/biff8-spec.md §3.4, §3.5
 */

import type { DefinedName } from "./defined-names.js"
import { escapeLiteralTags, tidyScriptTags, wrapScript } from "../script-tags.js"
import type { SstRun } from "./sst.js"
import { escapeLiteralDollar, MAX_TABLE_CELLS } from "../table/builder.js"
import { ALL_CELLS, markCell, type HidingStyles, type SheetHides, type ValueKind } from "../xlsx/invisible.js"
import {
  OP_NUMBER,
  OP_RK,
  OP_MULRK,
  OP_LABELSST,
  OP_LABEL,
  OP_RSTRING,
  OP_FORMULA,
  OP_STRING,
  OP_BOOLERR,
  OP_BLANK,
  OP_MULBLANK,
  OP_MERGECELLS,
  OP_SHRFMLA,
  OP_ARRAY,
  OP_TABLE,
  OP_HLINK,
  OP_ROW,
  OP_COLINFO,
  OP_CONDFMT,
  OP_CONDFMT12,
  OP_BKHIM,
  OP_BOF,
  OP_EOF,
  DT_CHART,
  DT_MACRO,
  OP_CONTINUE,
  decodeBof,
  decodeMulRk,
  decodeRk,
  readCellHeader,
  type BiffRecord,
  type CellHeader,
} from "./record.js"
import { decodeUtf16Le, decodeCompressed } from "./encoding.js"
import { decodeHLink, hyperlinkRgce } from "./hlink.js"
import type { SheetMerge } from "../xlsx/sheet-blocks.js"
import type { SheetLink } from "../xlsx/sheet-links.js"
import type { SheetCell } from "../types.js"
import type { SheetCells } from "../xlsx/sheet-cells.js"
import { formulaText } from "./formula-text.js"
import { FormulaGroups } from "./formula-groups.js"

export type CellValue = string | number | boolean | null

export interface RawCell {
  row: number
  col: number
  value: CellValue
}

export type MergeRange = SheetMerge

type CellError = "number" | "sst" | "formulaString" | "record"

export interface RawSheet {
  /** 시트 시작 BOF의 절대 오프셋 */
  bofOffset: number
  cells: RawCell[]
  merges: MergeRange[]
  firstErrorRowByKind?: Map<CellError, number | undefined>
  /** 칸이 표 칸 상한(MAX_TABLE_CELLS)에 닿아 뒤 칸을 담지 않았다 */
  capped?: boolean
  /** 병합이 표 칸 상한에 닿아 뒤 병합을 담지 않았다 */
  mergesCapped?: boolean
  /** 칸 하이퍼링크(HLink): 링크를 건 칸 범위와 거르기 전 바깥 주소, 레코드 차례대로 */
  links?: SheetLink[]
}

/** BIFF8 열 끝(IV): 그 밖 좌표는 손상 레코드다. 시트 칸은 표 열 상한(200)이 아니라 칸 예산으로 막는다(xlsx/sheet-blocks) */
export const BIFF8_COLS = 256

function cellRow({ data }: BiffRecord): number | undefined {
  return data.length >= 2 ? data.readUInt16LE(0) : undefined
}

/** BIFF8 표준 에러 코드 → 표시 문자열 */
export function errorCodeToText(code: number): string {
  switch (code) {
    case 0x00:
      return "#NULL!"
    case 0x07:
      return "#DIV/0!"
    case 0x0f:
      return "#VALUE!"
    case 0x17:
      return "#REF!"
    case 0x1d:
      return "#NAME?"
    case 0x24:
      return "#NUM!"
    case 0x2a:
      return "#N/A"
    default:
      return `#ERR${code}`
  }
}

/**
 * Formula 레코드의 결과값 디코딩.
 *   val 8바이트:
 *     val[6..8] == 0xFFFF 이고:
 *       val[0]=0x00: 결과가 문자열 → 직후 String 레코드 참조
 *       val[0]=0x01: boolean → val[2] (0/1)
 *       val[0]=0x02: error → val[2]
 *       val[0]=0x03: empty
 *     그 외: double로 해석
 *
 * 반환:
 *   - 문자열 결과 신호: { kind: 'stringRef' }
 *   - 그 외: { kind: 'value', value: ... }
 */
type FormulaResult =
  | { kind: "stringRef" }
  | { kind: "value"; value: CellValue }

function decodeFormulaResult(val: Buffer): FormulaResult | null {
  const tail = val.readUInt16LE(6)
  if (tail === 0xffff) {
    const code = val.readUInt8(0)
    if (code === 0x00) return { kind: "stringRef" }
    if (code === 0x01 && val[2] <= 1) return { kind: "value", value: val[2] === 1 }
    if (code === 0x02) return { kind: "value", value: errorCodeToText(val.readUInt8(2)) }
    if (code === 0x03) return { kind: "value", value: null }
    return null
  }
  return { kind: "value", value: val.readDoubleLE(0) }
}

/** Label·RString은 칸 머리 뒤, 수식 결과 String은 처음부터 cch(2)와 글자 폭(1)이 온다.
 * 글이 이어지면 CONTINUE마다 폭을 다시 읽는다. cch를 못 채운 글은 일부만 값으로 내지 않는다. */
function decodeCellString(records: BiffRecord[], at: number): { text: string; last: number } | null {
  const { opcode, data } = records[at]
  const start = opcode === OP_STRING ? 0 : 6
  if (data.length < start + 3) return null
  const cch = data.readUInt16LE(start)
  let part = data.subarray(start + 2)
  let text = "", last = at
  while (true) {
    if (!part.length || part[0] > 1) return null
    const wide = part[0] === 1
    const bytes = Math.min(part.length - 1, (cch - text.length) * (wide ? 2 : 1))
    if (wide && bytes % 2) return null
    const chunk = part.subarray(1, 1 + bytes)
    text += wide ? decodeUtf16Le(chunk) : decodeCompressed(chunk)
    if (text.length === cch) {
      const tail = part.subarray(1 + bytes)
      // RString은 글 뒤에 글꼴 구간 수(2)와 구간마다 글자 위치·글꼴 번호(4)가 붙는다.
      if (opcode === OP_RSTRING) {
        if (tail.length < 2 || tail.length !== 2 + tail.readUInt16LE(0) * 4) return null
        for (let p = 2; p < tail.length; p += 4) {
          const from = tail.readUInt16LE(p)
          if (from >= cch || (p > 2 && from <= tail.readUInt16LE(p - 4))) return null
        }
      } else if (tail.length) {
        // 일부 UTF-16 Label은 cch에 세지 않은 NUL 하나로 끝난다.
        if (opcode !== OP_LABEL || !wide || tail.length !== 2 || tail.readUInt16LE(0) !== 0) return null
      }
      return { text, last }
    }
    if (records[last + 1]?.opcode !== OP_CONTINUE) return null
    part = records[++last].data
  }
}

/** SST 글 → 칸 글: 리터럴 $·태그 모양 글자를 이스케이프하고, 첨자 run 이 있으면 run 조각마다 <sup>·<sub> 로 감싼다 */
function sstCellText(text: string, runs: SstRun[] | undefined): string {
  const esc = (t: string) => escapeLiteralTags(escapeLiteralDollar(t))
  if (!runs) return esc(text)
  let out = esc(text.slice(0, runs[0][0]))
  for (let k = 0; k < runs.length; k++) {
    const end = k + 1 < runs.length ? runs[k + 1][0] : text.length
    out += wrapScript(esc(text.slice(runs[k][0], end)), runs[k][1])
  }
  return tidyScriptTags(out)
}

/**
 * 단일 Worksheet 서브스트림 (BOF~EOF) 의 셀 레코드 추출.
 * @param records 전체 레코드 배열
 * @param bofIndex 본 시트 BOF의 records 인덱스
 * @param sst 디코딩된 SST
 * @param convertNum 숫자 셀 변환 훅 (날짜 서식 xf → ISO 문자열) — 미지정 시 숫자 그대로
 * @param look 글을 안 보이게 하는 서식과, 이 시트에서 안 보이는 것을 모을 곳
 * @returns RawSheet — 다음 시트로 넘어갈 수 있는 endIndex 포함
 */
export function extractSheetCells(
  records: BiffRecord[],
  bofIndex: number,
  sst: string[],
  convertNum?: (n: number, ixfe: number) => CellValue,
  sstRuns?: Map<number, SstRun[]>,
  look?: { styles: HidingStyles; hides: SheetHides },
  capture?: {
    collector: SheetCells; pageNumber: number; formats: SheetCell["numberFormat"][]
    macroLabel?: (name: string) => boolean
    sheetNames?: FormulaSheets; ifError?: boolean; blankNames?: ReadonlySet<number>; definedName?: DefinedName
  },
): { sheet: RawSheet; endIndex: number } {
  const cells: RawCell[] = []
  const merges: MergeRange[] = []
  const links: SheetLink[] = []
  const formulaLinks: SheetLink[] = [] // HYPERLINK 수식 칸의 주소: 한 칸에 둘 다 있으면 HLink 를 쓰게 뒤에 붙인다(XLSX 와 같다)
  const bofOffset = records[bofIndex].offset
  const macro = decodeBof(records[bofIndex].data)?.dt === DT_MACRO
  const groups = capture && !macro ? new FormulaGroups() : undefined
  const standardFormula = { linkUsage: { used: false } }
  const pendingIf = new Map<number, { cell: SheetCell; text: string; nameIndices?: number[] }[]>()
  // 이스케이프한 SST 글: 같은 문자열을 가리키는 칸은 한 글을 같이 쓴다($·< 가 든 문자열을 칸마다 새로 만들면 칸 수만큼 곱으로 커졌다)
  const escapedSst = new Map<number, string>()
  // 칸은 해당 형식의 열 끝 안만, 시트마다 표 칸 상한까지만 담는다. 종전엔 밖 칸도 객체로 다 만든 뒤 표로 펼 때 버려, MULRK 레코드
  // (칸 10,920개)로 된 16.5MB XLS 가 RSS 953MB, 열 256 안 칸만 31MB 면 2.2GB 였다. 상한에 닿으면 뒤 칸은 건너뛰고 병합만 더 읽는다
  let capped = false, mergesCapped = false
  const firstErrorRowByKind = new Map<CellError, number | undefined>()
  const invalid = (kind: CellError, row?: number): void => {
    const first = firstErrorRowByKind.get(kind)
    if (first === undefined || (row !== undefined && row + 1 < first)) firstErrorRowByKind.set(kind, row === undefined ? undefined : row + 1)
  }
  const collect = ({ row, col, ixfe }: CellHeader, raw: CellValue, kind: ValueKind, rec: BiffRecord): void => {
    if (!capture || capture.collector.full || col >= BIFF8_COLS) return
    const { collector, pageNumber, formats } = capture
    const at = { pageNumber, row, col }
    let cell: SheetCell
    if (raw === null) cell = { ...at, type: "uncached", raw, formula: true }
    else if (typeof raw === "number" && !Number.isFinite(raw)) {
      if (rec.opcode !== OP_NUMBER && rec.opcode !== OP_FORMULA) return
      const bits = "0x" + rec.data.readBigUInt64LE(6).toString(16)
      cell = { ...at, type: "nonfinite", raw: null, bits }
    } else if (typeof raw === "number") cell = { ...at, type: "number", raw }
    else if (typeof raw === "boolean") cell = { ...at, type: "boolean", raw }
    else cell = { ...at, type: kind === "other" ? "error" : "string", raw }
    if (formats[ixfe]) cell.numberFormat = formats[ixfe]
    let expanded: string | undefined
    let nameIndices: number[] | undefined
    let block: "IF" | "END.IF" | undefined
    if (rec.opcode === OP_FORMULA) {
      const end = rec.data.length >= 22 ? 22 + rec.data.readUInt16LE(20) : 0
      cell.formula = true
      if (rec.data[22] === 1 || rec.data[22] === 2) groups?.add(cell, rec.data, records[i + 1])
      else if (macro && capture.macroLabel && end > 22 && end === rec.data.length && !(rec.data[14] & 8)) {
        const { macroLabel, definedName } = capture
        expanded = formulaText(rec.data.subarray(22), undefined, undefined, { macroLabel, definedName })
      } else if (!macro && end > 22 && end <= rec.data.length) {
        // 공유 표시가 남아 있어도 PtgExp 대신 식을 직접 저장한 칸이 있다.
        const tokens = rec.data.subarray(22, end)
        const extra = end < rec.data.length ? rec.data.subarray(end) : undefined
        const text = formulaText(tokens, undefined, capture.sheetNames, standardFormula, extra)
        if (text) {
          if (standardFormula.linkUsage.used) expanded = text
          else cell.formula = text
        } else {
          const { sheetNames, ifError, blankNames } = capture
          if (blankNames?.size) nameIndices = []
          expanded = formulaText(tokens, undefined, sheetNames, {
            ifError, blankNames, definedName: capture.definedName, nameIndices, legacy: true, onBlock: name => { block = name },
          }, extra)
        }
      }
    }
    collector.add(cell)
    if (!expanded) return
    if (block === "IF") {
      const stack = pendingIf.get(col) ?? []
      if (stack.length < 8) stack.push({ cell, text: expanded, nameIndices })
      else stack.length = 0
      pendingIf.set(col, stack)
      return
    }
    if (block === "END.IF") {
      const start = pendingIf.get(col)?.pop()
      if (!start || start.cell.row >= row) return
      if (collector.expandFormula(start.cell, start.text) && start.nameIndices?.length) {
        start.cell.formulaNameIndices = start.nameIndices
      }
    }
    if (collector.expandFormula(cell, expanded) && nameIndices?.length) cell.formulaNameIndices = nameIndices
  }
  const add = (h: CellHeader, value: CellValue, kind: ValueKind, isst?: number, linkLabel?: string): void => {
    const { row, col, ixfe } = h
    if (col >= BIFF8_COLS) return
    if (cells.length >= MAX_TABLE_CELLS) { capped = true; return }
    if (typeof value === "number" && !Number.isFinite(value)) {
      invalid("number", row)
      if (capture) collect(h, value, kind, records[i])
      return
    }
    if (capture && (isst === undefined || sst[isst] !== undefined)) collect(h, value, kind, records[i])
    if (typeof value === "number" && convertNum) value = convertNum(value, ixfe)
    else if (isst !== undefined) {
      let escaped = escapedSst.get(isst)
      if (escaped === undefined) escapedSst.set(isst, (escaped = sstCellText(sst[isst] ?? "", sstRuns?.get(isst))))
      value = escaped
    } else if (kind === "text") {
      const text = value ?? (linkLabel || null)
      if (typeof text === "string") value = escapeLiteralTags(escapeLiteralDollar(text))
    }
    cells.push({ row, col, value })
    const xf = look?.styles.xfs.get(ixfe), runs = isst === undefined ? undefined : look?.styles.runs.get(isst)
    if (look && (xf || runs) && value !== null && value !== "") markCell(look.hides, row, col, xf, kind, runs)
  }

  let ended = false
  let i = bofIndex + 1
  while (i < records.length) {
    const rec = records[i]
    if (rec.opcode === OP_EOF) {
      ended = rec.data.length === 0
      i++
      break
    }
    if (rec.opcode === OP_BOF) {
      // 칸에 띄운 차트는 시트 흐름 가운데의 차트 하위 흐름(BOF dt=0x20 … EOF)이다([MS-XLS] 2.1.7.20.5·2.1.7.20.6 OBJ = Obj *Continue *CHART).
      // 제 EOF 까지 건너뛴다: 그 뒤에 병합(MergeCells)이 온다. 종전엔 여기서 멈춰 차트가 든 시트의 병합이 다 빠졌다
      if (rec.data.length >= 4 && rec.data.readUInt16LE(2) === DT_CHART) {
        let depth = 0
        for (i++; i < records.length; i++) {
          if (records[i].opcode === OP_BOF) depth++
          else if (records[i].opcode === OP_EOF && depth-- === 0) break
        }
        i++
        continue
      }
      // 그 밖의 새 서브스트림 시작(EOF 없이 다음 시트) — 안전장치
      break
    }

    switch (rec.opcode) {
      case OP_NUMBER: {
        const h = readCellHeader(rec)
        if (h && rec.data.length >= 14) add(h, rec.data.readDoubleLE(6), "number")
        else invalid("record", cellRow(rec))
        break
      }
      case OP_RK: {
        const h = readCellHeader(rec)
        if (h && rec.data.length >= 10) add(h, decodeRk(rec.data.readInt32LE(6)), "number")
        else invalid("record", cellRow(rec))
        break
      }
      case OP_MULRK: {
        const m = decodeMulRk(rec.data, BIFF8_COLS)
        if (!m || m.malformed) invalid("record", cellRow(rec))
        if (m) {
          for (const c of m.cells) {
            add({ row: m.row, col: c.col, ixfe: c.ixfe }, c.value, "number")
          }
        }
        break
      }
      case OP_LABELSST: {
        const h = readCellHeader(rec)
        const isst = rec.data.length >= 10 ? rec.data.readUInt32LE(6) : undefined
        if (isst === undefined || sst[isst] === undefined) invalid("sst", cellRow(rec))
        if (h && isst !== undefined) add(h, sst[isst] ?? "", "text", isst)
        break
      }
      case OP_LABEL:
      case OP_RSTRING: {
        const h = readCellHeader(rec)
        const value = decodeCellString(records, i)
        if (h && value) {
          add(h, value.text, "text")
          i = value.last
        } else invalid("record", cellRow(rec))
        break
      }
      case OP_FORMULA: {
        const h = readCellHeader(rec)
        if (h && rec.data.length >= 14) {
          const result = decodeFormulaResult(rec.data.subarray(6, 14))
          if (!result) { invalid("record", h.row); break }
          // 수식 토큰(CellParsedFormula [MS-XLS] 2.5.198.3): cce(2) · rgce(cce)
          const link = !macro && rec.data.length > 22 && formulaLinks.length < MAX_TABLE_CELLS && h.col < BIFF8_COLS
            ? hyperlinkRgce(rec.data.subarray(22, 22 + rec.data.readUInt16LE(20))) : null
          if (link && !link.target.startsWith("#")) formulaLinks.push({ row: h.row, col: h.col, target: link.target })
          if (result.kind === "stringRef") {
            // 수식의 긴 배열 데이터와 범위 레코드가 결과 String 앞에 올 수 있다([MS-XLS] 2.1.7.20.6).
            let j = i + 1
            if (rec.data.length > 22) {
              while (records[j]?.opcode === OP_CONTINUE && records[j].data.length) j++
            }
            while (records[j]?.opcode === OP_SHRFMLA || records[j]?.opcode === OP_ARRAY || records[j]?.opcode === OP_TABLE) {
              j++
              while (records[j]?.opcode === OP_CONTINUE && records[j].data.length) j++
            }
            const value = records[j]?.opcode === OP_STRING ? decodeCellString(records, j) : null
            if (value) {
              add(h, value.text, "text")
              i = value.last
            } else {
              invalid("formulaString", h.row)
              collect(h, null, "text", rec)
            }
          } else {
            // 결과가 빈 글로 남은 칸(계산한 적 없음)도 HYPERLINK 의 결과는 둘째 인자 그대로라 상수면 화면 글을 안다
            const v = result.value
            add(h, v, typeof v === "number" ? "number" : v === null ? "text" : "other", undefined, link?.label)
          }
        } else invalid("record", cellRow(rec))
        break
      }
      case OP_BOOLERR: {
        const h = readCellHeader(rec)
        const v = rec.data[6], flag = rec.data[7]
        if (h && (flag === 1 || (flag === 0 && v <= 1))) add(h, flag === 1 ? errorCodeToText(v) : v === 1, "other")
        else invalid("record", cellRow(rec))
        break
      }
      case OP_BLANK:
      case OP_MULBLANK: {
        // 빈 셀은 결과 그리드에서 자연 처리됨 — 명시적 추가 안 함
        break
      }
      case OP_MERGECELLS: {
        if (rec.data.length >= 2) {
          const cmcs = rec.data.readUInt16LE(0)
          for (let k = 0, off = 2; k < cmcs && off + 8 <= rec.data.length; k++, off += 8) {
            const range = {
              r1: rec.data.readUInt16LE(off), c1: rec.data.readUInt16LE(off + 4),
              r2: rec.data.readUInt16LE(off + 2), c2: rec.data.readUInt16LE(off + 6),
            }
            // 칸처럼 열 끝 밖 병합은 버리고 표 칸 상한까지만 담는다(병합 하나가 칸 하나를 머리로 가지므로 그 밖은 쓰이지 않는다).
            // 종전엔 레코드마다 병합 1,027개를 다 객체로 만들어 8.3MB XLS(병합 102만 개)가 RSS 342MB 로, 크기에 비례해 늘었다
            if (range.c1 >= BIFF8_COLS) continue
            if (merges.length >= MAX_TABLE_CELLS) { mergesCapped = true; break }
            merges.push(range)
          }
        }
        break
      }
      case OP_HLINK: {
        // 칸 하이퍼링크: 칸 읽기와 같은 걸음에서 모은다(링크 칸은 칸 상한 안만 쓰이므로 링크도 그 수까지)
        const l = !macro && links.length < MAX_TABLE_CELLS ? decodeHLink(rec.data) : null
        if (l && l.col < BIFF8_COLS) links.push({ row: l.row, col: l.col, endRow: l.endRow, endCol: l.endCol, target: l.url, ...(l.location ? { location: l.location } : {}) })
        break
      }
      // 보이지 않는 글(xlsx/invisible.ts): 숨긴 행·열과, 흰 글자를 보이게 하는 칠(조건부 서식의 범위, 시트 배경 그림)
      case OP_ROW:
        if (look && rec.data.length >= 14 && rec.data.readUInt16LE(12) & 0x20) look.hides.rows.add(rec.data.readUInt16LE(0))
        break
      case OP_COLINFO:
        if (look && rec.data.length >= 10 && rec.data.readUInt16LE(8) & 0x01) look.hides.cols.push([rec.data.readUInt16LE(0), rec.data.readUInt16LE(2)])
        break
      case OP_CONDFMT:
      case OP_CONDFMT12: {
        // refBound(rwFirst rwLast colFirst colLast): CondFmt 는 ccf(2)·플래그(2) 뒤, CondFmt12 는 그 앞에 머리 12바이트가 더 있다
        const at = rec.opcode === OP_CONDFMT ? 4 : 16
        if (!look || rec.data.length < at + 8) break
        const [r1, r2, c1, c2] = [0, 2, 4, 6].map(k => rec.data.readUInt16LE(at + k))
        look.hides.painted.push({ r1, c1, r2, c2 })
        break
      }
      case OP_BKHIM:
        look?.hides.painted.push(ALL_CELLS)
        break
      default:
        // 무시 (Window, GUTS, etc)
        break
    }

    i++
  }

  if (capture && !capture.collector.full) {
    const complete = ended && !capped && !firstErrorRowByKind.has("record")
    groups?.expand(capture.collector, complete, capture.sheetNames, capture.definedName)
  }
  for (const l of formulaLinks) links.push(l)
  return {
    sheet: {
      bofOffset, cells, merges,
      ...(firstErrorRowByKind.size ? { firstErrorRowByKind } : {}),
      ...(links.length ? { links } : {}), ...(capped ? { capped } : {}), ...(mergesCapped ? { mergesCapped } : {}),
    },
    endIndex: i,
  }
}
