import { claimMemo, memoBudget, noteDropped, type MemoBudget } from "../memo-notes.js"
import { hasRequestedPagesAfter, parsePageRange } from "../page-range.js"
import { escapeLiteralTags } from "../script-tags.js"
import { budgetedChartBlocks } from "../shared/chart-budget.js"
import { blocksToMarkdown, escapeLiteralDollar, literalLabel, MAX_COLS, MAX_ROWS, MAX_TABLE_CELLS, newTableCellBudget, type TableCellBudget } from "../table/builder.js"
import type { DocumentMetadata, InternalParseResult, IRBlock, MemoNote, ParseOptions, ParseWarning } from "../types.js"
import { KordocError, sanitizeHref } from "../utils.js"
import { a1ToZeroBasedCell, MAX_SHEET_TEXT, sheetToBlocks } from "../xlsx/sheet-blocks.js"
import { MAX_SHEETS, type Cell8Sheet, type Cell8Workbook } from "./projection.js"
import { readCell8 } from "./runtime.js"

const literalText = (text: string) => escapeLiteralTags(escapeLiteralDollar(text))

export const renderCellMemo = (text: string) => literalLabel(literalText(text), false)

function metadataOf(workbook: Cell8Workbook): DocumentMetadata {
  const properties = workbook.core_properties
  return {
    pageCount: workbook.sourceSheetCount,
    title: properties?.title?.trim(),
    author: properties?.creator?.trim(),
    description: properties?.description?.trim(),
    createdAt: properties?.created?.trim(),
    modifiedAt: properties?.modified?.trim(),
  }
}

export async function extractCellMetadataOnly(buffer: ArrayBuffer) {
  const workbook = await readCell8(buffer, { metadataOnly: true, sheetIndices: [] })
  const limit = workbook.diagnostics.find(diagnostic => diagnostic.code === "sheet_limit_reached")
  const warnings: ParseWarning[] = limit ? [{ code: "PARTIAL_PARSE", message: limit.message }] : []
  return { metadata: metadataOf(workbook), warnings }
}

function lowerBound(sorted: number[], value: number): number {
  let lo = 0, hi = sorted.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (sorted[mid] < value) lo = mid + 1
    else hi = mid
  }
  return lo
}

function cellLinks(sheet: Cell8Sheet, rows: Map<number, string[]>, budget: { visits: number; text: number }) {
  const links = new Map<number, Map<number, string>>()
  const columns = new Map<number, number[]>()
  let rowNumbers: number[] | undefined
  function add(row: number, column: number, href: string) {
    if (!rows.get(row)?.[column]) return
    let perRow = links.get(row)
    if (!perRow) links.set(row, perRow = new Map())
    if (perRow.has(column)) return
    // 한 주소가 여러 칸에 반복되어도 통합 문서 전체의 출력 크기를 제한한다.
    budget.text -= href.length
    if (budget.text < 0) throw oversizedResult()
    perRow.set(column, href)
  }

  for (const link of sheet.hyperlinks) {
    const href = link.target ? sanitizeHref(link.target) : null
    if (!href) continue
    const [from, to] = link.range.split(":")
    const [r1, c1] = a1ToZeroBasedCell(from)
    if (!to) {
      add(r1, c1, href)
      continue
    }
    // 범위 안의 실제 값만 찾는다. 빈 행·열을 펼치지 않고 겹친 범위의 반복 방문도 제한한다.
    const [r2, c2] = a1ToZeroBasedCell(to)
    rowNumbers ??= [...rows.keys()].sort((a, b) => a - b)
    for (let i = lowerBound(rowNumbers, r1); i < rowNumbers.length && rowNumbers[i] <= r2; i++) {
      if (--budget.visits < 0) throw oversizedResult()
      const row = rowNumbers[i]
      let cols = columns.get(row)
      if (!cols) {
        cols = Object.keys(rows.get(row)!).map(Number)
        columns.set(row, cols)
      }
      for (let j = lowerBound(cols, c1); j < cols.length && cols[j] <= c2; j++) {
        if (--budget.visits < 0) throw oversizedResult()
        add(row, cols[j], href)
      }
    }
  }
  return links
}

function cellMemos(
  sheet: Cell8Sheet, linkLabels: Map<number, string[]>, blocks: IRBlock[], firstBlock: number, budget: MemoBudget,
): MemoNote[] {
  if (!sheet.comments.length) return []
  const tableIndex = blocks.findIndex(block => block.type === "table")
  const table = blocks[tableIndex]?.table
  const sourceRows = new Set(table?.sourceRows)
  const sourceCols = new Set(table?.sourceCols)
  // 중복된 표시 글도 원본 좌표로 구분한다. 큰 희소 시트는 메모가 있는 칸만 색인한다.
  const key = (row: number, col: number) => row + "," + col
  const targets = new Map<string, { paragraph: string; blockIndex?: number }>()
  for (const comment of sheet.comments) {
    const [row, col] = a1ToZeroBasedCell(comment.address)
    targets.set(key(row, col), {
      paragraph: linkLabels.get(row)?.[col] ?? "",
      ...(sourceRows.has(row) && sourceCols.has(col) ? { blockIndex: firstBlock + tableIndex } : {}),
    })
  }
  // IR의 \$·\<u> 대신 저장된 표시 글을 메모 원문으로 쓴다.
  for (const [row, col, display] of sheet.cells) {
    if (!display) continue
    const target = targets.get(key(row - 1, col - 1))
    if (target) target.paragraph = display.trim()
  }
  if (!table) blocks.forEach((block, index) => {
    if (!block.sourceCell) return
    const target = targets.get(key(block.sourceCell.row, block.sourceCell.col))
    if (target) target.blockIndex = firstBlock + index
  })
  const memos: MemoNote[] = []
  for (const comment of sheet.comments) {
    const note = comment.text.replace(/\r\n?/g, "\n").trim()
    const author = comment.author?.trim()
    const text = author && note.startsWith(author + ":") ? note.slice(author.length + 1).trim() : note
    if (!text) continue
    const { paragraph, blockIndex } = targets.get(key(...a1ToZeroBasedCell(comment.address)))!
    const clipped = claimMemo({ text, anchor: paragraph || comment.address, paragraph, offset: 0 }, budget)
    if (clipped) memos.push({
      text, ...clipped,
      sourceCell: { sheetNumber: sheet.order + 1, address: comment.address },
      ...(author ? { author } : {}),
      ...(blockIndex !== undefined ? { blockIndex } : {}),
    })
  }
  return memos
}

export function appendCharts(
  sheet: Pick<Cell8Sheet, "order" | "charts">, blocks: IRBlock[], budget: TableCellBudget, warnings: ParseWarning[],
): void {
  const pageNumber = sheet.order + 1
  for (const chart of sheet.charts) {
    const title = chart.title ? literalText(chart.title) : undefined
    if (!chart.series.length) {
      if (title) blocks.push({ type: "paragraph", text: title, pageNumber, preserveWhitespace: true, literalText: true })
      continue
    }

    const categories = new Map<number, string>()
    const positions = new Set<number>()
    const series = chart.series.map(entry => {
      for (const { index, value } of entry.categories) {
        if (!categories.has(index)) categories.set(index, value)
        positions.add(index)
      }
      for (const point of entry.values) positions.add(point.index)
      return new Map(entry.values.map(point => [point.index, point.value]))
    })
    const columns = series.length + 1
    const rows = positions.size + 1
    if (columns > MAX_COLS || rows > MAX_ROWS) throw oversizedResult()
    const refused = budget.refused

    const order = [...positions].sort((a, b) => a - b)
    const rendered = budgetedChartBlocks({
      title,
      kinds: [...new Set(chart.series.map(entry => literalText(entry.kind)))],
      categories: order.map(index => literalText(categories.get(index) || String(index + 1))),
      series: chart.series.map((entry, i) => ({
        name: entry.name ? literalText(entry.name) : `계열 ${i + 1}`,
        values: order.map(index => literalText(series[i].get(index) ?? "")),
      })),
    }, budget, pageNumber, true)
    for (const block of rendered) {
      if (block.table) block.table.literalText = true
      else block.literalText = true
      blocks.push(block)
    }
    if (budget.refused > refused) {
      warnings.push({ code: "TRUNCATED_TABLE", page: pageNumber, message: "차트가 표 칸 예산을 넘어 항목과 값을 문단으로 냈습니다" })
    }
  }
}

const oversizedResult = () => new KordocError("한셀 표가 결과 크기 상한을 초과했습니다. 페이지 범위를 줄여 다시 시도하세요", "OUTPUT_TOO_LARGE")

export async function parseCellDocument(buffer: ArrayBuffer, options?: ParseOptions): Promise<InternalParseResult> {
  const charts = options?.charts === true && options.layoutTables !== "keep"
  const pages = options?.pages !== undefined ? parsePageRange(options.pages, MAX_SHEETS) : undefined
  const workbook = await readCell8(buffer, { charts, sheetIndices: pages && Array.from(pages, page => page - 1) })
  const blocks: IRBlock[] = []
  const warnings: ParseWarning[] = []
  const memos: MemoNote[] = []

  if (options?.pages && hasRequestedPagesAfter(options.pages, workbook.sheet_count, workbook.sourceSheetCount)) {
    warnings.push({
      code: "PARTIAL_PARSE",
      message: `요청한 쪽 범위(${options.pages})에 시트 수 상한(${workbook.sheet_count})으로 읽지 못한 시트가 포함되어 있습니다`,
    })
  }

  // Charts and worksheet tables share the workbook's total cell budget.
  const budget = { left: MAX_SHEET_TEXT, cells: newTableCellBudget(), rowOverflow: "paragraphs" as const }
  const notes = memoBudget()
  const linkBudget = { visits: MAX_TABLE_CELLS, text: MAX_SHEET_TEXT }

  const pagesById = new Map(workbook.sheets.map(sheet => [sheet.id, sheet.order + 1]))
  for (const diagnostic of workbook.diagnostics) {
    const page = diagnostic.sheet_id === undefined ? undefined : pagesById.get(diagnostic.sheet_id)
    if (diagnostic.severity === "info" || (page !== undefined && pages && !pages.has(page))) continue
    warnings.push({ code: "PARTIAL_PARSE", message: diagnostic.message, ...(page !== undefined ? { page } : {}) })
  }

  for (const sheet of workbook.sheets) {
    const page = sheet.order + 1
    if (pages && !pages.has(page)) continue
    options?.onProgress?.(page, workbook.sourceSheetCount)
    for (const diagnostic of sheet.diagnostics) {
      if (diagnostic.severity !== "info") warnings.push({ code: "PARTIAL_PARSE", message: diagnostic.message, page })
    }

    const rows = new Map<number, string[]>()
    let maxCol = -1
    function put(row: number, col: number, display: string) {
      let cells = rows.get(row)
      if (!cells) rows.set(row, cells = [])
      cells[col] = literalText(display)
      maxCol = Math.max(maxCol, col)
    }
    // Untack supplies the saved display, including the result stored in a formula cache.
    for (const [row, col, display] of sheet.cells) {
      if (display) put(row - 1, col - 1, display)
    }
    // 단일 셀의 링크에만 표시 글이 저장되기도 한다.
    const linkLabels = new Map<number, string[]>()
    for (const link of sheet.hyperlinks) {
      if (!link.display || link.range.includes(":")) continue
      const [row, col] = a1ToZeroBasedCell(link.range)
      if (rows.get(row)?.[col]) continue
      put(row, col, link.display)
      if (sheet.comments.length || sheet.merges.length) {
        let labels = linkLabels.get(row)
        if (!labels) linkLabels.set(row, labels = [])
        labels[col] = link.display.trim()
      }
    }
    const keepEmptyCols = options?.keepTrailingEmptyCols
    if (keepEmptyCols && sheet.observed_bounds) {
      const [from, to = from] = sheet.observed_bounds.split(":")
      maxCol = Math.max(maxCol, a1ToZeroBasedCell(to)[1])
    }
    const merges = sheet.merges.map(ref => {
      const [from, to = from] = ref.split(":")
      const [r1, c1] = a1ToZeroBasedCell(from)
      const [r2, c2] = a1ToZeroBasedCell(to)
      if (keepEmptyCols) maxCol = Math.max(maxCol, c2)
      return { r1, c1, r2, c2 }
    })
    const sheetBlocks = sheetToBlocks(literalText(sheet.name), rows, maxCol, merges, sheet.order, warnings, keepEmptyCols, budget, {
      preserveWhitespace: true, links: cellLinks(sheet, rows, linkBudget), linkLabels,
    })
    // A sparse sheet can produce one paragraph per populated cell, above the argument limit.
    for (const memo of cellMemos(sheet, linkLabels, sheetBlocks, blocks.length, notes)) memos.push(memo)
    for (const block of sheetBlocks) blocks.push(block)
    if (charts) appendCharts(sheet, blocks, budget.cells, warnings)
    for (const drawing of sheet.drawing_text) {
      const text = drawing.paragraphs.join("\n")
      if (text.trim()) blocks.push({ type: "paragraph", text: literalText(text), pageNumber: page, preserveWhitespace: true, literalText: true })
    }
  }

  noteDropped(notes, warnings)
  if (workbook.extraction_status === "partial" && !warnings.some(warning => warning.code === "PARTIAL_PARSE")) {
    warnings.push({ code: "PARTIAL_PARSE", message: "한셀 문서의 일부 기능을 읽을 수 없습니다" })
  }

  return {
    blocks,
    markdown: blocksToMarkdown(blocks, options),
    metadata: metadataOf(workbook),
    warnings: warnings.length ? warnings : undefined,
    ...(memos.length ? { memos } : {}),
  }
}
