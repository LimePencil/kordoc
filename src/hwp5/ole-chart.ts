/**
 * HWP·HWPX 의 OLE 개체(4바이트 길이 머리 + 복합 문서) 읽기.
 */
import { readCfb, findCfb } from "./cfb-read.js"
import { parseChartXml } from "../shared/chart-xml.js"
import { pushCapped } from "../shared/warning-cap.js"
import { sanitizeError } from "../utils.js"
import { budgetedChartBlocks } from "../shared/chart-budget.js"
import type { TableCellBudget } from "../table/builder.js"
import { parseXlsDocumentSync } from "../xls/parser.js"
import { isWorkbookStream } from "../xls/workbook-stream.js"
import { SHEET_TABLE_REFUSED, type SheetTextBudget } from "../xlsx/sheet-blocks.js"
import type { InternalParseResult, IRBlock, ParseWarning } from "../types.js"

// 개체 안 복합 문서는 우리 읽기로 연다: 라이브러리는 순환 사슬에서 끝없이 돌고 깊은 디렉터리에서 경로가 제곱으로 분다(readCfb 가 상한에서 던진다)
const storageOf = (data: Buffer | undefined) => {
  if (!data || data.length < 12) return null
  try {
    return readCfb(data.subarray(4))
  } catch {
    return null
  }
}

/**
 * rhwp 가 차트로 그리는 OLE 개체인가: 복합 문서 맨 위에 빈 것이 아닌 OOXMLChartContents 스트림이나 Contents(대소문자 무시, 옛 한글 차트)
 * 스트림이 있다(rhwp parser/ole_container.rs 와 같은 판정). 엑셀 개체(Workbook)·그 밖 개체는 문서 조판 없이 건너뛴다(chartImages).
 * unreadable: 복합 문서로 읽지 못한 자료를 무엇으로 볼지
 */
export function oleHoldsChart(data: Buffer | undefined, unreadable = false): boolean {
  const CFB_MAGIC = "d0cf11e0"
  const cfb = data && data.length >= 8 && data.toString("hex", 0, 4) === CFB_MAGIC
    ? (() => { try { return readCfb(data) } catch { return null } })()
    : storageOf(data)
  if (!cfb) return unreadable
  const root = cfb.FullPaths[0] ?? ""
  return cfb.FileIndex.some((e, i) => e.type === 2 && e.size > 0 && cfb.FullPaths[i] === root + e.name
    && (e.name === "OOXMLChartContents" || e.name.toLowerCase() === "contents"))
}

export function oleChartXml(data: Buffer | undefined): Buffer | null {
  const cfb = storageOf(data)
  if (!cfb) return null
  const nested = cfb.FileIndex.some(e => e.type === 1)
  const e = findCfb(cfb, nested ? "/OOXMLChartContents" : "OOXMLChartContents")
  return e?.content?.length ? Buffer.from(e.content) : null
}

/**
 * OLE 개체 → 블록: 차트면 차트 표, 엑셀 개체면 시트 표(캡션 "엑셀 개체: 시트 이름"). 못 읽는 개체는 빈 배열.
 * sheetText 는 바깥 문서 하나의 시트 글자 예산: 문서의 엑셀 개체가 함께 쓴다(개체마다 통합 문서 예산을 새로 잡으면 개체 수만큼 곱해졌다)
 */
export function oleObjectBlocks(data: Buffer | undefined, warnings?: ParseWarning[], budget?: TableCellBudget, sheetText?: SheetTextBudget): IRBlock[] {
  const xml = oleChartXml(data)
  if (xml) {
    const chart = parseChartXml(xml.toString("utf8"), warnings)
    return chart ? budgetedChartBlocks(chart, budget) : []
  }
  return data && data.length >= 12 ? workbookStorageBlocks(data.subarray(4), warnings, budget, sheetText) : []
}

/**
 * 엑셀 개체의 복합 문서(머리 없는 저장소 바이트) → 시트 표(캡션 "엑셀 개체: 시트 이름"). Workbook·Book 스트림이 없거나 못 읽으면 빈 배열.
 * HWP·HWPX OLE 개체(4바이트 길이 머리 뒤)와 PPT 바깥 개체 저장소(ExOleObjStg)가 같이 쓴다
 */
export function workbookStorageBlocks(storage: Buffer, warnings?: ParseWarning[], budget?: TableCellBudget, sheetText?: SheetTextBudget): IRBlock[] {
  try {
    const cfb = readCfb(storage)
    const nested = cfb.FileIndex.some(e => e.type === 1)
    const workbook = cfb.FileIndex.some((e, i) => e.type === 2 && isWorkbookStream(e.name)
      && (!nested || cfb.FullPaths[i] === cfb.FullPaths[0] + e.name))
    if (!workbook) return []
  } catch {
    return []
  }
  try {
    // 시트 표는 바깥 문서의 표 칸 예산을 함께 쓴다: 개체마다 새 예산이면 엑셀 개체 수만큼 곱해졌다
    return workbookTables(parseXlsDocumentSync(storage, undefined, budget, sheetText), warnings)
  } catch (err) {
    const why = sanitizeError(err)
    if (warnings) pushCapped(warnings, "엑셀 개체", why, { code: "PARTIAL_PARSE", message: `엑셀 개체를 읽지 못했습니다. ${why}` })
    return []
  }
}

/** 읽은 통합 문서(XLS·XLSX) → 바깥 문서에 넣을 시트 표. 캡션은 "엑셀 개체: 시트 이름" */
export function workbookTables(r: InternalParseResult, warnings?: ParseWarning[]): IRBlock[] {
  const out: IRBlock[] = []
  const refused = new Set<number>()
  for (const w of r.warnings ?? []) {
    if (w.code === "TRUNCATED_TABLE" && w.message.endsWith(SHEET_TABLE_REFUSED)) {
      if (w.page !== undefined) refused.add(w.page)
    } else if (w.code === "TRUNCATED_TABLE" || w.code === "INVISIBLE_TEXT" || w.code === "PARTIAL_PARSE") {
      warnings?.push({ code: w.code, message: `엑셀 개체 ${w.message}` })
    }
  }
  // 표 칸 예산에 걸려 표 대신 칸 글 문단을 낸 시트는 캡션 줄과 칸 글 줄을 문단 하나로 낸다(표만 고르면 그 시트 글이 빠진다.
  // 칸 글이 수십만 줄이어도 블록은 시트마다 하나라 부른 쪽이 펼쳐 넣어도 된다)
  const texts = new Map<IRBlock, string[]>()
  let sheet: number | undefined
  let caption = "엑셀 개체"
  let lines: string[] | null = null
  for (const b of r.blocks) {
    if (sheet !== b.pageNumber) {
      sheet = b.pageNumber
      caption = "엑셀 개체"
      lines = null
    }
    if (b.type === "heading") {
      caption = b.text ? `엑셀 개체: ${b.text}` : "엑셀 개체"
      // 표가 없으면 시트 제목이 원본 병합 좌표를 가진다. 칸 글 문단이 있으면 이 캡션에 이어 붙인다.
      if (b.sourceMerges?.length) {
        const p: IRBlock = { type: "paragraph", text: caption, sourceMerges: b.sourceMerges }
        texts.set(p, (lines = [caption]))
        out.push(p)
        continue
      }
    } else if (b.type === "table" && b.table) out.push({ ...b, table: { ...b.table, caption } })
    else if (b.type === "paragraph" && b.pageNumber !== undefined && refused.has(b.pageNumber) && b.text) {
      if (!lines) {
        const p: IRBlock = { type: "paragraph", text: "" }
        texts.set(p, (lines = [caption]))
        out.push(p)
      }
      lines.push(b.text)
      continue
    }
    lines = null
  }
  for (const [p, l] of texts) p.text = l.join("\n")
  return out
}
