/** XML Spreadsheet 2003 — SpreadsheetML의 Table·Row·Cell·Data를 공용 시트 표로 옮긴다. */
import type { InternalParseResult, IRBlock, ParseOptions, ParseWarning } from "../types.js"
import { MAX_XML_SPREADSHEET_BYTES, SPREADSHEET_NS as NS } from "../detect.js"
import { createXmlParser, xmlText } from "../hwpx/parser-shared.js"
import { invisibleLog, reportInvisible } from "../invisible-text.js"
import { decodeCp949 } from "../shared/cp949.js"
import { childrenByLocalName } from "../shared/xml.js"
import { escapeLiteralTags } from "../script-tags.js"
import { blocksToMarkdown, escapeLiteralDollar, MAX_TABLE_CELLS } from "../table/builder.js"
import { KordocError } from "../utils.js"
import { MAX_SHEET_COLS, MAX_SHEET_ROWS, MAX_SHEET_TEXT, selectSheets, sheetToBlocks, type SheetMerge, type SheetTextBudget } from "../xlsx/sheet-blocks.js"
import { invisibleCells, noteSheetInvisible, sheetHides, type SheetHides } from "../xlsx/invisible.js"
import { SheetCells } from "../xlsx/sheet-cells.js"
import { addXmlCell, type SourceCell } from "../xlsx/xml-cell.js"
import { formattedXmlValue, xmlFormats, type XmlFormats } from "./xml-formats.js"

const EXCEL_NS = "urn:schemas-microsoft-com:office:excel"
const VALIDATION_FIELDS = new Set([
  "Range", "Type", "Qualifier", "Min", "Max", "Value", "UseBlank", "CellRangeList",
  "InputTitle", "InputMessage", "ErrorStyle", "ErrorTitle", "ErrorMessage", "NoInputMessage", "NoErrorMessage",
])

/** 단일 XML은 UTF-8·UTF-16 밖의 인코딩도 선언한다. UTF-16의 바이트 순서는 BOM이나 첫 '<'로 구분한다. */
function spreadsheetText(bytes: Uint8Array): string {
  let head = xmlText(bytes.subarray(0, 4096))
  if (/^\s*<\?xml\s/.test(head) && !head.includes("?>")) {
    head = xmlText(bytes.subarray(0, bytes.indexOf(0x3e) + 2)) // 첫 '>'까지, UTF-16LE의 뒤 바이트 포함
  }
  const declared = /^\s*<\?xml\s[^?]*?\bencoding\s*=\s*["']([^"']*)["']/i.exec(head)?.[1]
  if (declared === undefined) return xmlText(bytes)
  let label = declared.toLowerCase()
  if (label === "utf-16" && (bytes[0] === 0xfe || bytes[0] === 0)) label = "utf-16be"
  if (["cp949", "ms949", "x-windows-949", "euc_kr"].includes(label)) label = "euc-kr"
  try {
    const decoder = new TextDecoder(label, { fatal: true })
    return decoder.encoding === "euc-kr" ? decodeCp949(bytes, true) : decoder.decode(bytes)
  } catch {
    throw new KordocError("XML 시트: 선언된 인코딩으로 문서를 읽을 수 없습니다")
  }
}

function children(parent: Element, name: string, namespace = NS): Element[] {
  return childrenByLocalName(parent, name).filter(el => el.namespaceURI === namespace)
}

function sheetHidden(sheet: Element): boolean {
  const options = children(sheet, "WorksheetOptions", EXCEL_NS)[0]
  if (!options) return false
  const state = children(options, "Visible", EXCEL_NS)[0]?.textContent?.trim()
  return state === "SheetHidden" || state === "SheetVeryHidden"
}

function integer(el: Element, name: string, fallback: number): number {
  const value = el.getAttributeNS(NS, name)?.trim()
  if (value === undefined) return fallback
  if (!/^\d+$/.test(value) || !Number.isSafeInteger(Number(value))) throw new KordocError(`XML 시트: 잘못된 ${name} 값입니다`)
  return Number(value)
}

function cellValue(style: string, text: string, type: string, formats?: XmlFormats): string {
  if (formats) {
    const shown = formattedXmlValue(formats, style, text, type)
    if (shown !== null) return shown
  }
  if (type === "Boolean") {
    const value = text.trim()
    if (value === "1") return "TRUE"
    if (value === "0") return "FALSE"
  }
  return escapeLiteralTags(escapeLiteralDollar(text))
}

const hidden = (el: Element): boolean => /^(?:1|true)$/.test(el.getAttributeNS(NS, "Hidden")?.trim() ?? "")

type HiddenRun = { end: number }

function* tableCells(table: Element, hiddenRows?: Map<number, HiddenRun>) {
  // Index는 표 시작점 기준 1부터 센다. 세로 병합이 차지한 열은 다음 암시적 칸을 놓을 때 건너뛴다.
  const top = integer(table, "TopCell", 1) - 1
  const left = integer(table, "LeftCell", 1) - 1
  if (top < 0 || top >= MAX_SHEET_ROWS || left < 0 || left >= MAX_SHEET_COLS) throw new KordocError("XML 시트: 표 시작점이 시트 범위를 벗어납니다")
  const occupiedUntil = new Uint32Array(MAX_SHEET_COLS)
  let nextRow = top, remaining = MAX_TABLE_CELLS
  let run: HiddenRun | undefined
  for (const row of children(table, "Row")) {
    const r = top + integer(row, "Index", nextRow - top + 1) - 1
    // Span은 같은 서식의 뒤 행 수다. 값은 현재 행에만 둔다.
    const span = integer(row, "Span", 0)
    if (r < nextRow || r + span >= MAX_SHEET_ROWS) {
      throw new KordocError("XML 시트: 행 위치를 확인할 수 없습니다")
    }
    nextRow = r + span + 1
    const cells = children(row, "Cell")
    // 빈 행까지 이어지는 숨김 범위의 끝을 공유한다. 큰 Span을 행 수만큼 펼치지 않는다.
    if (hiddenRows && hidden(row)) {
      if (run?.end === r - 1) run.end = nextRow - 1
      else run = { end: nextRow - 1 }
      if (cells.length) hiddenRows.set(r, run)
    }
    let nextCol = left
    for (const cell of cells) {
      while (occupiedUntil[nextCol] > r) {
        if (--remaining < 0) throw new KordocError("XML 시트: 병합 칸 상한을 넘었습니다")
        nextCol++
      }
      const c = left + integer(cell, "Index", nextCol - left + 1) - 1
      const c2 = c + integer(cell, "MergeAcross", 0)
      const r2 = r + integer(cell, "MergeDown", 0)
      if (c < nextCol || c2 >= MAX_SHEET_COLS || r2 >= MAX_SHEET_ROWS) throw new KordocError("XML 시트: 칸 위치를 확인할 수 없습니다")
      for (let col = c; col <= c2; col++) {
        if (--remaining < 0) throw new KordocError("XML 시트: 표 칸 상한을 넘었습니다")
        if (occupiedUntil[col] > r) throw new KordocError("XML 시트: 병합 범위가 겹칩니다")
        occupiedUntil[col] = r2 + 1
      }
      yield { cell, r, c, r2, c2 }
      nextCol = c2 + 1
    }
  }
}

function readColumns(table: Element, hides: SheetHides, styles: boolean): string[] | undefined {
  const columns: string[] | undefined = styles ? [] : undefined
  const left = integer(table, "LeftCell", 1) - 1
  let next = left
  for (const column of children(table, "Column")) {
    let start, end
    try {
      start = left + integer(column, "Index", next - left + 1) - 1
      end = start + integer(column, "Span", 0) + 1
    } catch (err) {
      // 기본 읽기에서는 열 서식의 잘못된 주소 때문에 칸 값을 버리지 않는다.
      if (styles || !(err instanceof KordocError)) throw err
      break
    }
    if (start < next || end > MAX_SHEET_COLS) break
    if (hidden(column)) hides.cols.push([start, end - 1])
    if (columns) {
      const style = column.getAttributeNS(NS, "StyleID")
      if (style !== null) for (let i = start; i < end; i++) columns[i] = style
    }
    next = end
  }
  return columns
}

function readTable(table: Element | undefined, pageNumber: number, hides: SheetHides, formats?: XmlFormats, source?: { collector: SheetCells; formats: XmlFormats }) {
  const rows = new Map<number, string[]>()
  const merges: SheetMerge[] = []
  let maxCol = -1
  const hiddenRows = new Map<number, HiddenRun>()
  const columns = table ? readColumns(table, hides, !!(formats || source)) : undefined
  const fallback = table?.getAttributeNS(NS, "StyleID") ?? "Default"
  if (table) for (const { cell, r, c, r2, c2 } of tableCells(table, hiddenRows)) {
    const style = columns ? cell.getAttributeNS(NS, "StyleID") ?? (cell.parentNode as Element).getAttributeNS(NS, "StyleID") ?? columns[c] ?? fallback : fallback
    let values = rows.get(r)
    if (!values) rows.set(r, values = [])
    const data = children(cell, "Data")[0]
    const text = data ? data.textContent ?? "" : undefined
    const type = data?.getAttributeNS(NS, "Type") ?? "String"
    if (source && !source.collector.full) {
      const item: SourceCell = { pageNumber, row: r, col: c }
      const formula = cell.getAttributeNS(NS, "Formula")
      if (formula !== null) item.formula = formula.replace(/^=/, "") || true
      const code = source.formats.styles.get(style)?.code
      if (code) item.numberFormat = { code }
      addXmlCell(source.collector, item, type, text)
    }
    values[c] = text === undefined ? "" : cellValue(style, text, type, formats)
    if (c !== c2 || r !== r2) merges.push({ r1: r, c1: c, r2, c2 })
    maxCol = Math.max(maxCol, c2)
  }
  for (const r of hiddenRows.keys()) hides.rows.add(r)
  // 전부 숨긴 행 안에서 끝나는 병합은 머리 칸만으로 판정한다. 원본 병합 범위는 그대로 둔다.
  const visibleMerges = hiddenRows.size ? merges.filter(m => (hiddenRows.get(m.r1)?.end ?? -1) < m.r2) : merges
  return { rows, merges, maxCol, unseen: invisibleCells(rows, visibleMerges, hides) }
}

/** 빈 시트만 고른 경우에 한해 다른 시트에서 읽을 수 있는 첫 칸까지만 본다. 표나 경고는 만들지 않는다. */
function canSelectBlank(sheets: Element[], filter: Set<number>, originals: boolean): boolean {
  for (const page of filter) {
    const sheet = sheets[page - 1]
    if (!sheet.getAttributeNS(NS, "Name")) return false
    const table = children(sheet, "Table")[0]
    for (const node of sheet.childNodes) {
      if (node.nodeType !== 1) {
        if ((node.nodeType === 3 || node.nodeType === 4) && node.textContent?.trim()) return false
        continue
      }
      const child = node as Element
      if (child.namespaceURI === EXCEL_NS && child.localName === "WorksheetOptions") continue
      if (child.namespaceURI === EXCEL_NS && child.localName === "AutoFilter") {
        if (!child.getAttributeNS(EXCEL_NS, "Range")?.trim() || child.textContent?.trim()) return false
        for (const el of child.getElementsByTagName("*")) {
          if (el.namespaceURI !== EXCEL_NS || !["AutoFilterColumn", "AutoFilterAnd", "AutoFilterOr", "AutoFilterCondition"].includes(el.localName)) return false
        }
        continue
      }
      if (child.namespaceURI === EXCEL_NS && child.localName === "DataValidation") {
        let hasRange = false
        for (const field of child.childNodes) {
          if (field.nodeType !== 1) {
            if ((field.nodeType === 3 || field.nodeType === 4) && field.textContent?.trim()) return false
            continue
          }
          const el = field as Element
          if (el.namespaceURI !== EXCEL_NS || !VALIDATION_FIELDS.has(el.localName) || el.getElementsByTagName("*").length) return false
          if (el.localName === "Range" && el.textContent?.trim()) hasRange = true
        }
        if (!hasRange) return false
        continue
      }
      if (child.namespaceURI === NS && child.localName === "Names") {
        if (child.textContent?.trim()) return false
        for (const el of child.getElementsByTagName("*")) {
          if (el.namespaceURI !== NS || el.localName !== "NamedRange") return false
        }
        continue
      }
      if (child.namespaceURI === EXCEL_NS && child.localName === "PageBreaks") {
        if (/[^\d\s]/.test(child.textContent ?? "")) return false
        for (const el of child.getElementsByTagName("*")) {
          if (el.namespaceURI !== EXCEL_NS) return false
        }
        continue
      }
      if (child.namespaceURI !== NS || child.localName !== "Table") return false
      if (child !== table) continue
      if (child.textContent?.trim()) return false
      for (const el of child.getElementsByTagName("*")) {
        if (el.namespaceURI !== NS) return false
        if (el.getAttributeNS(NS, "Formula") !== null || el.getAttributeNS(NS, "HRef") !== null) return false
        if (el.localName === "Data") {
          const cell = el.parentNode as Element
          if (cell.localName !== "Cell" || children(cell, "Data").length !== 1) return false
          if ((el.getAttributeNS(NS, "Type") ?? "String") !== "String") return false
        } else if (el.localName === "NamedCell") {
          if ((el.parentNode as Element).localName !== "Cell" || !el.getAttributeNS(NS, "Name")?.trim() || el.getElementsByTagName("*").length) return false
        } else if (!["Column", "Row", "Cell"].includes(el.localName)) return false
      }
    }
  }
  return sheets.some((sheet, i) => {
    if (filter.has(i + 1)) return false
    const table = children(sheet, "Table")[0]
    if (!table) return false
    try {
      for (const { cell, r, c, r2, c2 } of tableCells(table)) {
        const data = children(cell, "Data")[0]
        if (r !== r2 || c !== c2 || data?.textContent) return true
        if (originals && (cell.getAttributeNS(NS, "Formula") !== null || (data && (data.getAttributeNS(NS, "Type") ?? "String") === "String"))) return true
      }
    } catch (err) {
      if (!(err instanceof KordocError)) throw err
    }
    return false
  })
}

export function parseXmlSpreadsheet(buffer: ArrayBuffer, options?: ParseOptions, budget: SheetTextBudget = { left: MAX_SHEET_TEXT }): InternalParseResult {
  if (buffer.byteLength > MAX_XML_SPREADSHEET_BYTES) throw new KordocError("XML 시트 파일 크기 초과 (50MB)")
  const warnings: ParseWarning[] = [{
    code: "PARTIAL_PARSE",
    sheetIssue: "format",
    message: options?.sheetCells
      ? "XML 시트의 원본 값과 수식을 읽었습니다. 수식을 계산하거나 조건부 서식을 적용하지 않았습니다."
      : options?.xlsxFormat
        ? "XML 시트의 칸 값과 병합, 일부 숫자 서식을 읽었습니다. 수식은 저장된 결과만 읽고 조건부 서식은 적용하지 않았습니다."
        : "XML 시트의 칸 값과 병합을 읽었습니다. 수식은 저장된 결과만 읽고 서식은 적용하지 않았습니다.",
  }]
  // DOM 파서가 DOCTYPE 선언만 건너뛴다. 원문에서 지우면 CDATA 안의 같은 글도 사라진다.
  const xml = spreadsheetText(new Uint8Array(buffer)).replace(/^\uFEFF/, "")
  const root = createXmlParser(warnings).parseFromString(xml).documentElement
  if (root.localName !== "Workbook" || root.namespaceURI !== NS) throw new KordocError("XML 시트: Workbook 루트 요소가 올바르지 않습니다")
  const formats = options?.xlsxFormat || options?.sheetCells ? xmlFormats(root) : undefined
  const source = options?.sheetCells && formats ? { collector: new SheetCells(warnings), formats } : undefined
  const sheets = children(root, "Worksheet")
  if (!sheets.length) throw new KordocError("XML 시트 목록을 찾을 수 없습니다")
  const { pageCount, pages } = selectSheets(sheets.length, options?.pages, warnings)
  const blocks: IRBlock[] = []
  const invisible = invisibleLog()
  for (const page of pages) {
    const i = page - 1
    options?.onProgress?.(page, pageCount)
    const sheet = sheets[i]
    const name = sheet.getAttributeNS(NS, "Name") ?? ""
    const tables = children(sheet, "Table")
    if (tables.length > 1) warnings.push({ page: i + 1, code: "PARTIAL_PARSE", message: "XML 시트에 표가 여러 개 있어 첫 표만 읽었습니다." })
    const hides = sheetHides(sheetHidden(sheet))
    const { rows, merges, maxCol, unseen } = readTable(tables[0], i + 1, hides, options?.xlsxFormat ? formats : undefined, source)
    const parts = sheetToBlocks(name, rows, maxCol, merges, i, warnings, options?.keepTrailingEmptyCols, budget)
    const tableBlock = parts.find(b => b.type === "table")
    if (hides.sheet && tableBlock?.table) tableBlock.table.sourceSheetHidden = true
    noteSheetInvisible(invisible, unseen, page, tableBlock)
    for (const block of parts) blocks.push(block)
  }
  if (pages.size && !source?.collector.cells.length && !blocks.some(b => b.type !== "heading" || b.sourceMerges?.length)
      && !(pages.size < pageCount && canSelectBlank(sheets, pages, !!source))) {
    throw new KordocError("XML 시트에서 지원하는 칸 값이나 병합 범위를 찾을 수 없습니다")
  }
  reportInvisible(invisible, blocks, warnings)
  return {
    markdown: blocksToMarkdown(blocks, { tableFormat: options?.tableFormat }), blocks, metadata: { pageCount }, warnings,
    ...(source ? { sheetCells: source.collector.cells } : {}),
  }
}
