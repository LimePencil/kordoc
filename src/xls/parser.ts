/**
 * XLS (BIFF8) 파서 — Workbook 스트림 → IRBlock[].
 *
 * 흐름:
 *   1. cfb-lenient로 OLE2 컨테이너 → "Workbook" 스트림 추출
 *   2. readRecords로 BIFF 레코드 시퀀스 파싱
 *   3. Globals 서브스트림: BoundSheet8 수집 + SST 디코딩
 *   4. 각 시트 BOF 인덱스 찾기 → extractSheetCells
 *   5. RawSheet → heading + IRTable 블록 변환
 *
 * 참조: docs/biff8-spec.md
 */

import type {
  IRBlock,
  MemoNote,
  DocumentMetadata,
  InternalParseResult,
  ParseOptions,
  ParseWarning,
  SheetCell,
} from "../types.js"
import { KordocError } from "../utils.js"
import { blocksToMarkdown, MAX_TABLE_CELLS, type TableCellBudget } from "../table/builder.js"
import { parseLenientCfb } from "../hwp5/cfb-lenient.js"
import { DefinedNames } from "./defined-names.js"
import { workbookStreamNames } from "./workbook-stream.js"
import { summaryInfoMetadata } from "../hwp5/summary-info.js"
import {
  readRecords,
  decodeBof,
  MAX_RECORDS,
  OP_BOF,
  OP_EOF,
  OP_CONTINUE,
  OP_BOUNDSHEET8,
  OP_FILEPASS,
  OP_CODEPAGE,
  OP_DATE1904,
  OP_FORMAT,
  OP_XF, OP_FONT, OP_PALETTE,
  DT_GLOBALS,
  DT_WORKSHEET,
  DT_MACRO,
  DT_CHART,
  type BiffRecord,
} from "./record.js"
import { decodeSSTRuns, type SstRun } from "./sst.js"
import type { ScriptKind } from "../script-tags.js"
import { extractSheetCells, BIFF8_COLS, type RawSheet, type CellValue } from "./cell.js"
import { decodeUtf16Le } from "./encoding.js"
import { numberFormat, type NumberFormat } from "../xlsx/parser.js"
import { MAX_SHEET_TEXT, clipSheetMerge, selectSheets, sheetHeading, sheetToBlocks, type SheetTextBudget } from "../xlsx/sheet-blocks.js"
import { drawingTexts, sheetNotes, type DrawingText } from "./notes.js"
import { sheetChartTexts } from "./charts.js"
import { sheetPictureBlocks, workbookPictures } from "./pictures.js"
import { recordBudget } from "../ppt/record.js"
import { SheetCells } from "../xlsx/sheet-cells.js"
import { linkSheetCells } from "../xlsx/sheet-links.js"
import { locateMemoBlocks } from "../memo-notes.js"
import { invisibleLog, reportInvisible, type InvisibleLog } from "../invisible-text.js"
import { hiddenTexts, invisibleCells, noteSheetInvisible, sheetHides, type SheetHides } from "../xlsx/invisible.js"
import { fontAt, xlsHiding, type XlsHiding } from "./invisible.js"

/** 문서 정보 스트림에서 읽는 바이트 상한: 제목·지은이·날짜는 앞쪽에 있고 뒤는 미리보기 그림이다 */
const MAX_SUMMARY_BYTES = 1024 * 1024

// ─── BoundSheet8 ─────────────────────────────────

interface BoundSheet {
  name: string
  complete: boolean
  /** Workbook 스트림 절대 오프셋 — 본 시트 BOF 위치 */
  lbPlyPos: number
  /** [MS-XLS] 2.4.28: 0=Worksheet/Dialog, 1=Macro, 2=Chart, 6=VBA */
  dt: number
  /** 숨긴 시트(hsState 1 = 숨김, 2 = 아주 숨김) */
  hidden: boolean
}

/**
 * BoundSheet8 레코드 디코딩.
 * 구조: lbPlyPos(4) hsState(1) dt(1) stName(ShortXLUnicodeString)
 *   ShortXLUnicodeString: cch(1) flags(1) chars(...)
 *   flags bit 0: 1=UTF-16LE, 0=compressed
 */
function decodeBoundSheet(data: Buffer): BoundSheet | null {
  if (data.length < 8) return null
  const lbPlyPos = data.readUInt32LE(0)
  const hidden = (data.readUInt8(4) & 0x03) !== 0
  const dt = data.readUInt8(5)
  const cch = data.readUInt8(6)
  const flags = data.readUInt8(7)
  const highByte = (flags & 0x01) !== 0
  const start = 8

  let name: string
  if (highByte) {
    const end = Math.min(start + cch * 2, data.length)
    name = decodeUtf16Le(data.subarray(start, end))
  } else {
    const end = Math.min(start + cch, data.length)
    const slice = data.subarray(start, end)
    const padded = Buffer.alloc(slice.length * 2)
    for (let i = 0; i < slice.length; i++) padded[i * 2] = slice[i]
    name = decodeUtf16Le(padded)
  }

  const complete = flags <= 1 && data.length === start + cch * (highByte ? 2 : 1)
  return { name, complete, lbPlyPos, dt, hidden }
}

// ─── Globals 처리 ────────────────────────────────

interface GlobalsResult {
  sheets: (BoundSheet | null)[]
  sst: string[]
  /** isst → 첨자 run (첨자 run 이 든 문자열만) */
  sstRuns: Map<number, SstRun[]>
  codePage: number
  encrypted: boolean
  formats: Map<number, NumberFormat>
  cellFormats: SheetCell["numberFormat"][]
  ifError: boolean
  blankNames: ReadonlySet<number>
  definedNames: DefinedNames
  /** 글을 안 보이게 하는 서식 (invisible.ts) */
  hiding: XlsHiding
  /** Globals 서브스트림이 끝난 records 인덱스 */
  endIndex: number
}

/** Format 레코드(0x041E) 디코딩 — ifmt(2) + XLUnicodeString(cch(2) flags(1) rgb) */
function decodeFormatRecord(data: Buffer): { ifmt: number; code: string; complete: boolean } | null {
  if (data.length < 5) return null
  const ifmt = data.readUInt16LE(0)
  const cch = data.readUInt16LE(2)
  const flags = data.readUInt8(4)
  const highByte = (flags & 0x01) !== 0
  const start = 5

  let code: string
  if (highByte) {
    const end = Math.min(start + cch * 2, data.length)
    code = decodeUtf16Le(data.subarray(start, end))
  } else {
    const end = Math.min(start + cch, data.length)
    const slice = data.subarray(start, end)
    const padded = Buffer.alloc(slice.length * 2)
    for (let i = 0; i < slice.length; i++) padded[i * 2] = slice[i]
    code = decodeUtf16Le(padded)
  }
  return { ifmt, code, complete: flags <= 1 && data.length === start + cch * (highByte ? 2 : 1) }
}

// [MS-XLS] 2.4.150 Lbl. 숨긴 함수 선언 중 수식(cce)과 시트 범위(itab)가 없는 이름만 본다.
function declaresIfError(data: Buffer): boolean {
  const name = "_xlfn.IFERROR"
  if (data.length < 15 || data.readUInt16LE(0) !== 0x000b || data[2] !== 0 || data[3] !== name.length) return false
  if (data.readUInt16LE(4) !== 0 || data.readUInt16LE(8) !== 0) return false
  const wide = data[14]
  return wide <= 1 && data.length === 15 + name.length * (wide + 1)
    && data.toString(wide ? "utf16le" : "latin1", 15) === name
}

function processGlobals(records: BiffRecord[], options?: ParseOptions): GlobalsResult {
  const sheets: GlobalsResult["sheets"] = []
  let codePage = 1200
  let encrypted = false
  let ifError = false
  const blankNames = new Set<number>()
  const definedNames = new DefinedNames()
  let nameIndex = 0
  let date1904 = false
  const customFormats = new Map<number, string>()
  const cellFormats: SheetCell["numberFormat"][] = []
  const codes = options?.sheetCells ? new Map<number, string>() : undefined
  const xfs: Buffer[] = [] // XF 레코드 순서 = ixfe 인덱스
  const fonts: Buffer[] = [] // Font 레코드 순서 = 글꼴 번호 (fontAt)
  let palette: Buffer | undefined

  let i = 1
  while (i < records.length) {
    const r = records[i]
    if (r.opcode === OP_EOF) {
      i++
      break
    }
    if (r.opcode === OP_BOUNDSHEET8) {
      sheets.push(decodeBoundSheet(r.data))
    } else if (r.opcode === 0x0018 && options?.sheetCells) {
      // [MS-XLS] 2.5.198.76 PtgName은 Globals의 Lbl을 1부터 센다.
      nameIndex++
      if (records[i + 1]?.opcode !== OP_CONTINUE) {
        ifError ||= declaresIfError(r.data)
        const data = r.data
        if (data.length === 15 && data[14] === 1 && data.subarray(0, 14).every(b => b === 0)) blankNames.add(nameIndex)
        else definedNames.add(nameIndex, data)
      }
    } else if (r.opcode === OP_CODEPAGE && r.data.length >= 2) {
      codePage = r.data.readUInt16LE(0)
    } else if (r.opcode === OP_FILEPASS) {
      encrypted = true
    } else if (r.opcode === OP_DATE1904 && r.data.length >= 2) {
      date1904 = r.data.readUInt16LE(0) === 1
    } else if (r.opcode === OP_FORMAT) {
      const f = decodeFormatRecord(r.data)
      if (f) {
        customFormats.set(f.ifmt, f.code)
        if (f.complete) codes?.set(f.ifmt, f.code)
        else codes?.delete(f.ifmt)
      }
    } else if (r.opcode === OP_FONT) {
      fonts.push(r.data)
    } else if (r.opcode === OP_PALETTE) {
      palette = r.data
    } else if (r.opcode === OP_XF) {
      if (codes && cellFormats.length < 0x10000) cellFormats.push(r.data.length >= 4 ? { id: r.data.readUInt16LE(2) } : undefined)
      if (xfs.length < 0x10000) xfs.push(r.data)
    }
    i++
  }

  if (codes?.size) for (const format of cellFormats) {
    if (format?.id === undefined) continue
    const code = codes.get(format.id)
    if (code !== undefined) format.code = code
  }
  const formats = new Map<number, NumberFormat>()
  for (let k = 0; k < xfs.length; k++) {
    if (xfs[k].length < 4) continue
    const ifmt = xfs[k].readUInt16LE(2) // XF: ifnt(2) ifmt(2) …
    const format = numberFormat(ifmt, customFormats, date1904, options)
    if (format) formats.set(k, format)
  }

  // SST는 Globals 내부 어딘가 — 전체 records 검색하되 첫 EOF 이전만
  const globalsRecords = records.slice(0, i)
  // Font: dyHeight(2) flags(2) icv(2) bls(2) sss(2) …, sss 1 = 위첨자, 2 = 아래첨자 ([MS-XLS] 2.4.122)
  const fontScripts = fonts.map((d): ScriptKind | null => {
    const sss = d.length >= 10 ? d.readUInt16LE(8) : 0
    return sss === 1 ? "sup" : sss === 2 ? "sub" : null
  })
  const scriptOf = fontScripts.some(Boolean) ? (ifnt: number) => fontAt(fontScripts, ifnt) ?? null : undefined
  const hiding = xlsHiding(fonts, xfs, palette, customFormats)
  const { strings: sst, runs: sstRuns } = decodeSSTRuns(globalsRecords, scriptOf, hiding)

  return { sheets, sst, sstRuns, codePage, encrypted, formats, cellFormats, ifError, blankNames, definedNames, hiding, endIndex: i }
}

// ─── 시트 BOF 인덱스 찾기 ─────────────────────────

export function findSheetBofIndex(records: BiffRecord[], lbPlyPos: number): number {
  let lo = 0, hi = records.length
  while (lo < hi) {
    const mid = (lo + hi) >>> 1
    if (records[mid].offset < lbPlyPos) lo = mid + 1
    else hi = mid
  }
  const start = records[lo]
  if (start?.opcode !== OP_BOF) return -1
  return start.offset === lbPlyPos || records[lo - 1]?.opcode === OP_EOF ? lo : -1
}

// [MS-XLS] SupBook·ExternSheet·XTI. 자기 문서의 단일 워크시트만 연결한다.
// 시트 번호는 손상되거나 선택하지 않은 항목도 포함한 BoundSheet8 순서다.
function formulaSheets(records: BiffRecord[], globals: GlobalsResult, pages: ReadonlySet<number>) {
  let book = -1, self = -1, table: Buffer | undefined
  for (let i = 1; i < globals.endIndex; i++) {
    const { opcode, data } = records[i]
    if (opcode === 0x01ae) { // SupBook
      book++
      if (data.length === 4 && data.readUInt16LE(2) === 0x0401) {
        if (self !== -1) return
        self = book
      }
    } else if (opcode === 0x0017) { // ExternSheet
      if (table || self < 0 || data.length < 2 || data.length !== 2 + data.readUInt16LE(0) * 6) return
      table = data
    }
  }
  if (!table || globals.sheets.length > 0x8000) return
  const valid = formulaSheetNames(records, globals, pages)
  if (!valid) return
  const sheets = new Map<number, string>()
  for (let at = 2; at < table.length; at += 6) {
    const index = table.readInt16LE(at + 2)
    if (table.readUInt16LE(at) !== self || index !== table.readInt16LE(at + 4) || !pages.has(index + 1)) continue
    const name = valid.get(index + 1)
    if (name) sheets.set((at - 2) / 6, name)
  }
  return sheets.size ? sheets : undefined
}

// Lbl.itab은 BoundSheet8 순서를 1부터 센다.
function formulaSheetNames(records: BiffRecord[], globals: GlobalsResult, pages: ReadonlySet<number>) {
  const names = new Set<string>(), offsets = new Set<number>()
  for (const sheet of globals.sheets) {
    if (!sheet) continue
    const key = sheet.name.toUpperCase()
    if (names.has(key) || offsets.has(sheet.lbPlyPos)) return
    names.add(key)
    offsets.add(sheet.lbPlyPos)
  }
  const sheets = new Map<number, string>()
  for (const page of pages) {
    const sheet = globals.sheets[page - 1]
    if (!sheet?.complete || sheet.dt !== 0 || !sheet.name || sheet.name.length > 31) continue
    if (/^'|'$|[\u0000-\u001f\ud800-\udfff\\/:?*[\]]/u.test(sheet.name)) continue
    const bof = records[findSheetBofIndex(records, sheet.lbPlyPos)]
    if (bof?.offset !== sheet.lbPlyPos || decodeBof(bof.data)?.dt !== DT_WORKSHEET || bof.data.readUInt16LE(0) !== 0x0600) continue
    sheets.set(page, "'" + sheet.name.replaceAll("'", "''") + "'!")
  }
  return sheets.size ? sheets : undefined
}

// ─── RawSheet → IRBlock[] ────────────────────────

function cellValueToText(v: CellValue): string {
  if (v === null || v === undefined) return ""
  if (typeof v === "number") {
    // 부동소수점 아티팩트 정리
    if (Number.isInteger(v)) return v.toString()
    const cleaned = parseFloat(v.toPrecision(15)).toString()
    return cleaned
  }
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE"
  return v
}

function rawSheetToBlocks(
  sheetName: string,
  sheet: RawSheet,
  sheetIndex: number,
  warnings: ParseWarning[],
  options: ParseOptions | undefined,
  textBudget: SheetTextBudget,
  hides: SheetHides,
  invisible: InvisibleLog,
): IRBlock[] {
  const rows = new Map<number, string[]>()
  let maxCol = -1
  for (const c of sheet.cells) {
    let row = rows.get(c.row)
    if (!row) rows.set(c.row, (row = []))
    while (row.length <= c.col) row.push("")
    row[c.col] = cellValueToText(c.value)
    if (c.col > maxCol) maxCol = c.col
  }
  const merges = sheet.merges.map(m => clipSheetMerge(m, BIFF8_COLS))
  const unseen = invisibleCells(rows, merges, hides)
  // 칸 하이퍼링크 → "[글](주소)" (XLSX 칸 링크와 같은 도우미)
  if (sheet.links && options?.xlsxLinks !== false) linkSheetCells(rows, sheet.links)
  // 종전과 같이 병합 끝 열까지 표 폭에 넣는다 (셀 없는 병합 머리 행도 열이 산다)
  for (const m of merges) if (m.c2 > maxCol) maxCol = m.c2
  const blocks = sheetToBlocks(sheetName, rows, maxCol, merges, sheetIndex, warnings, options?.keepTrailingEmptyCols, textBudget)
  const tableBlock = blocks.find(b => b.type === "table")
  if (hides.sheet && tableBlock?.table) tableBlock.table.sourceSheetHidden = true
  noteSheetInvisible(invisible, unseen, sheetIndex + 1, tableBlock)
  return blocks
}

// ─── 메인 ─────────────────────────────────────────

export class UnsupportedXlsVersionError extends KordocError {}

export async function parseXlsDocument(buffer: ArrayBuffer, options?: ParseOptions): Promise<InternalParseResult> {
  // 시트 그림은 xlsxImages 를 켰을 때만(본문 칸 밖 자료, 끄면 출력 불변)
  return parseXlsDocumentSync(buffer, options, undefined, undefined, options?.xlsxImages === true)
}

/**
 * 동기판: HWP 문서 안 엑셀 개체(OLE)처럼 동기 파서 안에서 읽을 때.
 * tableCells 는 바깥 문서의 표 칸 예산: 주면 시트 표가 그 예산을 함께 쓴다(없으면 통합 문서마다 새 예산).
 * sheetText 는 바깥 문서의 시트 글자 예산: 주면 그 남은 양을 함께 쓴다(없으면 통합 문서마다 1,600만 자).
 * pictures 면 시트 그림을 그림 블록과 결과 images 로 낸다: 바깥 문서 안 개체로 읽을 때는 그림 이름이 바깥 문서 그림과 겹치니 끈다
 */
export function parseXlsDocumentSync(
  buffer: ArrayBuffer | Uint8Array,
  options?: ParseOptions,
  tableCells?: TableCellBudget,
  sheetText?: SheetTextBudget,
  pictures = false,
): InternalParseResult {
  const buf = buffer instanceof Uint8Array ? Buffer.from(buffer.buffer, buffer.byteOffset, buffer.byteLength) : Buffer.from(buffer)

  let cfb
  try {
    cfb = parseLenientCfb(buf)
  } catch (e) {
    throw new KordocError(
      `XLS: OLE2 시그니처 검증 실패 — ${e instanceof Error ? e.message : "알 수 없는 오류"}`,
    )
  }

  let wb: Buffer | null = null
  for (const name of workbookStreamNames(cfb)) {
    wb = cfb.findStream(name)
    if (wb) break
  }
  if (!wb) {
    throw new KordocError("XLS: Workbook 스트림이 없음 (BIFF5 또는 비표준 파일)")
  }

  if (wb.length < 4) throw new KordocError("XLS: 시그니처 레코드가 없음 (Workbook 스트림 손상)")
  if (wb.readUInt16LE(0) !== OP_BOF) throw new KordocError("XLS: 첫 레코드가 BOF가 아님")
  const firstBof = decodeBof(wb.subarray(4, 4 + wb.readUInt16LE(2)))
  if (!firstBof || firstBof.dt !== DT_GLOBALS) throw new KordocError("XLS: Globals 서브스트림 BOF 누락")
  if (firstBof.vers !== 0x0600) {
    throw new UnsupportedXlsVersionError(`XLS: 지원하지 않는 통합 문서 버전 0x${firstBof.vers.toString(16)}입니다. XLSX로 저장한 뒤 다시 시도하세요.`)
  }

  const readInfo: { truncated?: boolean } = {}
  const records = readRecords(wb, readInfo)
  const warnings: ParseWarning[] = []
  const charts = options?.charts === true && options.layoutTables !== "keep"

  const collector = options?.sheetCells ? new SheetCells(warnings) : undefined
  const globals = processGlobals(records, options)

  // 다른 포맷(HWP5/HWP3/HWPX)과 동일하게 throw → success:false + ENCRYPTED.
  // 종전엔 success:true + 빈 markdown 을 돌려줘 호출자가 실패를 감지 못했다.
  if (globals.encrypted) {
    throw new KordocError("XLS 파일이 암호화되어 있어 파싱할 수 없습니다")
  }

  if (!globals.sheets.length) {
    throw new KordocError("XLS: 시트 목록을 복구할 수 없습니다")
  }

  const convertNum = globals.formats.size
    ? (n: number, ixfe: number): CellValue => globals.formats.get(ixfe)?.(String(n)) ?? n
    : undefined

  // 레코드 상한에서 읽기를 멈췄으면 그 뒤가 빠졌다고 알린다. 멈춘 자리가 든 시트(시작이 마지막으로 읽은 레코드 앞인 시트 가운데
  // 가장 뒤)를 경고에 적는다. 종전엔 65,000행 × 16열 시트(레코드 104만 개)가 62,500행에서 경고 없이 끝났다
  if (readInfo.truncated) {
    const last = records[records.length - 1].offset
    let cut = -1
    globals.sheets.forEach((s, k) => { if (s && s.lbPlyPos <= last && s.lbPlyPos >= (globals.sheets[cut]?.lbPlyPos ?? -1)) cut = k })
    const later = globals.sheets.some(s => s && s.lbPlyPos > last)
    const where = cut < 0 ? "뒤 내용이" : `시트 "${globals.sheets[cut]?.name}" 의 뒤쪽 내용${later ? "과 그 뒤 시트가" : "이"}`
    warnings.push({ ...(cut >= 0 ? { page: cut + 1 } : {}), message: `XLS 레코드 ${MAX_RECORDS.toLocaleString("en-US")}개 상한에서 읽기를 멈춰 ${where} 빠졌습니다`, code: "PARTIAL_PARSE" })
  }

  const { pages, pageCount } = selectSheets(globals.sheets.length, options, warnings)
  const sheetNames = collector && formulaSheets(records, globals, pages)
  const localSheets = globals.definedNames.size ? formulaSheetNames(records, globals, pages) : undefined

  const allBlocks: IRBlock[] = []
  const invisible = invisibleLog()
  const memos: MemoNote[] = []
  // 바깥 문서가 준 글자 예산(OLE 엑셀 개체)이 있으면 그것을 같이 쓴다
  const textBudget: SheetTextBudget = sheetText ?? { left: MAX_SHEET_TEXT }
  textBudget.cells ??= tableCells
  const bofOwners = new Map<number, string>()
  let hasSelectedBof = false
  // 그림: OfficeArt 레코드 걷기는 통합 문서 하나에 예산 하나. QR(qrCodes)은 images: false 여도 그림을 읽는다(바이트는 parse() 가 뗀다)
  const drawingBudget = recordBudget()
  const store = pictures && pages.size ? workbookPictures(records, globals.endIndex, options?.images !== false || options?.qrCodes === true, drawingBudget) : undefined
  const lastPage = Math.max(0, ...pages)
  let declaredOffsets: Set<number> | undefined
  for (let i = 0; i < lastPage; i++) {
    const meta = globals.sheets[i]
    const selected = pages.has(i + 1)
    if (selected) options?.onProgress?.(i + 1, pageCount)
    if (!meta) {
      if (selected) warnings.push({ page: i + 1, message: "XLS 시트 목록 항목이 잘려 시트를 읽지 못했습니다", code: "PARTIAL_PARSE" })
      continue
    }
    const bofIdx = findSheetBofIndex(records, meta.lbPlyPos)
    const bof = records[bofIdx]
    if (bof && bof.offset !== meta.lbPlyPos && !declaredOffsets) {
      declaredOffsets = new Set()
      for (const s of globals.sheets) if (s) declaredOffsets.add(s.lbPlyPos)
    }
    const wrongOffset = bof && bof.offset !== meta.lbPlyPos && declaredOffsets?.has(bof.offset)
    const sheetBof = bof && !wrongOffset ? decodeBof(bof.data) : null
    const biff8 = sheetBof?.vers === firstBof.vers
    const worksheet = biff8 && meta.dt === 0 && sheetBof.dt === DT_WORKSHEET
    const macro = biff8 && meta.dt === 1 && sheetBof.dt === DT_MACRO
    const chartSheet = biff8 && charts && meta.dt === 2 && sheetBof.dt === DT_CHART
    const first = bofOwners.get(bofIdx)
    if ((worksheet || macro || chartSheet) && first === undefined) bofOwners.set(bofIdx, meta.name)

    if (!selected) continue
    if (!sheetBof || sheetBof.dt === DT_GLOBALS) {
      warnings.push({
        page: i + 1,
        message: `시트 "${meta.name}" BOF를 찾을 수 없음 (lbPlyPos=${meta.lbPlyPos})`,
        code: "PARTIAL_PARSE",
      })
      continue
    }

    // 차트 계열도 칸과 같은 레코드를 쓴다.
    if (!worksheet && !macro && !chartSheet) {
      const reason = !biff8 ? "통합 문서와 시트의 버전이 달라"
        : meta.dt === 2 || sheetBof.dt === DT_CHART ? "차트 내용을 읽지 못해" : "지원하지 않는 시트 종류라"
      allBlocks.push(sheetHeading(meta.name, i))
      warnings.push({ page: i + 1, message: `시트 "${meta.name}": ${reason} 이름만 냈습니다`, code: "PARTIAL_PARSE" })
      continue
    }
    if (first !== undefined) {
      warnings.push({ page: i + 1, message: `시트 "${meta.name}" 는 앞 시트 "${first}" 와 같은 시트 자리(lbPlyPos=${meta.lbPlyPos})를 가리켜 다시 읽지 않았습니다`, code: "PARTIAL_PARSE" })
      continue
    }
    hasSelectedBof = true

    try {
      const addDrawings = () => {
        const cut = textBudget.shapeCut ?? 0
        const items: Array<DrawingText | { record: number; block: IRBlock }> = chartSheet ? [] : drawingTexts(records, bofIdx, textBudget)
        if (charts) for (const item of sheetChartTexts(records, bofIdx, textBudget)) items.push(item)
        if (store && !chartSheet) {
          for (const item of sheetPictureBlocks(records, bofIdx, store, i + 1, warnings, drawingBudget, options?.imageAlt === true)) {
            const b = item.block
            if (b.alt && b.alt.length > textBudget.left) { delete b.alt; textBudget.left = 0 } else if (b.alt) textBudget.left -= b.alt.length
            items.push(item)
          }
        }
        for (const item of items.sort((a, b) => a.record - b.record)) {
          if ("block" in item) { allBlocks.push(item.block); continue }
          const block: IRBlock = { type: "paragraph", text: item.text, pageNumber: i + 1 }
          allBlocks.push(block)
          if (meta.hidden) noteSheetInvisible(invisible, hiddenTexts([item.text]), i + 1, block)
        }
        if ((textBudget.shapeCut ?? 0) > cut) warnings.push({
          page: i + 1, code: "PARTIAL_PARSE",
          message: `시트 "${meta.name}": 글자 예산이나 차트 항목 상한을 넘어 도형 글 일부를 읽지 않았습니다`,
        })
        return items.length > 0
      }
      if (chartSheet) {
        allBlocks.push(sheetHeading(meta.name, i))
        if (!addDrawings()) warnings.push({ page: i + 1, message: `시트 "${meta.name}": 차트 내용을 읽지 못해 이름만 냈습니다`, code: "PARTIAL_PARSE" })
        continue
      }
      const hides = sheetHides(meta.hidden)
      const capture = collector && {
        collector, pageNumber: i + 1, formats: globals.cellFormats, sheetNames,
        ifError: globals.ifError, blankNames: globals.blankNames,
        definedName: globals.definedNames.forSheet(i + 1, localSheets),
      }
      const { sheet } = extractSheetCells(records, bofIdx, globals.sst, convertNum, globals.sstRuns, { styles: globals.hiding.styles, hides }, capture)
      if (sheet.firstErrorRowByKind) {
        const reasons = {
          number: "숫자 값이 잘못된 칸을 건너뛰었습니다",
          sst: "공유 문자열(SST) 참조가 잘못되어 일부 칸의 글을 읽지 못했습니다",
          formulaString: "저장된 수식 결과 문자열이 없거나 잘린 칸을 건너뛰었습니다",
          record: "값이 잘렸거나 칸 정보가 맞지 않아 확인할 수 있는 값만 읽었습니다",
        }
        for (const [kind, row] of sheet.firstErrorRowByKind) {
          warnings.push({ page: i + 1, ...(row !== undefined ? { row } : {}), sheetIssue: "cell", message: `시트 "${meta.name}": ${reasons[kind]}`, code: "PARTIAL_PARSE" })
        }
      }
      if (sheet.capped) {
        warnings.push({ page: i + 1, message: `시트 "${meta.name}": 칸이 표 칸 상한(${MAX_TABLE_CELLS.toLocaleString("en-US")}개)을 넘어 뒤 칸은 읽지 않았습니다`, code: "TRUNCATED_TABLE" })
      }
      if (sheet.mergesCapped) {
        warnings.push({ page: i + 1, message: `시트 "${meta.name}": 병합이 표 칸 상한(${MAX_TABLE_CELLS.toLocaleString("en-US")}개)을 넘어 뒤 병합은 읽지 않았습니다`, code: "TRUNCATED_TABLE" })
      }
      const blocks = rawSheetToBlocks(meta.name, sheet, i, warnings, options, textBudget, hides, invisible)
      for (const b of blocks) allBlocks.push(b) // 표 칸 예산에 걸린 시트는 칸 글 문단 수십만 개라 펼침 인자로 넘기지 않는다
      if (macro) continue
      addDrawings()
      for (const m of sheetNotes(records, bofIdx, sheet.cells)) memos.push(m)
    } catch (e) {
      warnings.push({
        page: i + 1,
        message: `시트 "${meta.name}" 파싱 실패: ${e instanceof Error ? e.message : "알 수 없는 오류"}`,
        code: "PARTIAL_PARSE",
      })
    }
  }

  if (pages.size && !hasSelectedBof && !allBlocks.length) {
    throw new KordocError("XLS: 시트 시작 레코드(BOF)를 하나도 복구할 수 없습니다")
  }

  const metadata: DocumentMetadata = { pageCount }
  // 문서 정보(제목·지은이·날짜): OLE2 SummaryInformation, HWP5·PPT 와 같은 속성 집합. 스트림이 깨졌으면 정보 없이 낸다
  try {
    const name = cfb.rootStreamName(/^\x05SummaryInformation$/i)
    const summary = name && cfb.findStream(name, MAX_SUMMARY_BYTES)
    if (summary) summaryInfoMetadata(summary, metadata)
  } catch { /* 시트 글은 이미 읽었다 */ }
  const located = memos.length ? locateMemoBlocks(allBlocks, memos, warnings) : []
  reportInvisible(invisible, allBlocks, warnings)
  if (drawingBudget.exhausted) warnings.push({ message: "XLS 그리기 레코드가 상한을 넘어 뒤 그림은 읽지 않았습니다", code: "PARTIAL_PARSE" })

  return {
    markdown: blocksToMarkdown(allBlocks, { tableFormat: options?.tableFormat }),
    blocks: allBlocks,
    metadata,
    warnings: warnings.length > 0 ? warnings : undefined,
    ...(collector ? { sheetCells: collector.cells } : {}),
    ...(store?.images.length ? { images: store.images } : {}),
    ...(located.length ? { memos: located } : {}),
  }
}
