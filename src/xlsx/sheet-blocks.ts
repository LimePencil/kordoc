/**
 * 시트 → heading(시트명) + IRTable 블록 — XLSX·XLS 공용.
 *
 * 칸 글은 희소하게 받는다(행 번호 → 그 행의 열별 글). 셀 레코드 하나가 먼 좌표를 주장해도 그 사이 빈 칸을 미리
 * 깔지 않는다 — 종전 XLS 는 (maxRow+1)×(maxCol+1) 밀집 격자를 선할당해 셀 하나(65535행·999열)로 6,553만 칸·
 * 약 500MB 를 잡았다.
 *
 * 표로 펼치는 것은 글 있는 행 × 글 있는 열뿐이다(빈 행·열은 뺀다, #91 — keepAnchoredEmptyCols 면 열은 0 ~ maxCol). 행 상한은 열 수에 맞춘 칸 예산(`sheetRowCap`) —
 * 종전엔 열 수와 무관하게 1만 행에서 경고 없이 잘렸다(4열 사업체 명단 15,212행·59열 개표 결과 22,692행이 1만 행으로,
 * 칸 수로는 예산의 3%·29%). 예산을 넘는 시트는 뒤 행을 자르고 TRUNCATED_TABLE 경고를 낸다.
 */

import type { CellContext, IRBlock, IRTable, ParseOptions, ParseWarning, SheetMerge } from "../types.js"
import { firstPages } from "../page-range.js"
import { escapeLiteralTags } from "../script-tags.js"
import { buildTable, claimTableCells, escapeLiteralDollar, MAX_TABLE_CELLS, newTableCellBudget, SPARSE_GRID_RATIO, type TableCellBudget } from "../table/builder.js"

export type { SheetMerge }

/** XLSX 셀 주소의 행 상한 */
export const MAX_SHEET_ROWS = 1_048_576

/** XLSX 열 끝(XFD) — 시트 칸은 표 열 상한(MAX_COLS 200)이 아니라 칸 예산(sheetRowCap)으로 막는다. 종전엔 200열 밖 칸을 경고 없이
 *  버려 KOSIS 통계표(426열·365열)에서 칸 12,488개와 그 칸만 있던 행이 빠졌다 */
export const MAX_SHEET_COLS = 16_384

type ParsedMerge = SheetMerge & { clipped?: true }

export function clipSheetMerge(m: SheetMerge, cols = MAX_SHEET_COLS): ParsedMerge {
  if (m.r1 < MAX_SHEET_ROWS && m.r2 < MAX_SHEET_ROWS && m.c1 < cols && m.c2 < cols) return m
  return {
    r1: Math.min(m.r1, MAX_SHEET_ROWS - 1), c1: Math.min(m.c1, cols - 1),
    r2: Math.min(m.r2, MAX_SHEET_ROWS - 1), c2: Math.min(m.c2, cols - 1),
    clipped: true,
  }
}

function validSourceMerge({ r1, c1, r2, c2, clipped }: ParsedMerge): boolean {
  return !clipped
    && Number.isInteger(r1) && Number.isInteger(r2) && r1 >= 0 && r1 <= r2 && r2 < MAX_SHEET_ROWS
    && Number.isInteger(c1) && Number.isInteger(c2) && c1 >= 0 && c1 <= c2 && c2 < MAX_SHEET_COLS
}

/** 기본 및 범위 요청은 100개, 전체 요청도 통합 문서의 칸·글자 예산과 별도로 시트 수를 제한한다. */
export const MAX_SHEETS = 100
const MAX_ALL_SHEETS = 1_000

export function selectSheets(total: number, options?: Pick<ParseOptions, "pages" | "allSheets">, warnings?: ParseWarning[]) {
  const spec = options?.pages
  if (spec === undefined) {
    const limit = options?.allSheets ? MAX_ALL_SHEETS : MAX_SHEETS
    const count = Math.min(total, limit)
    if (total > limit) warnings?.push({
      code: "PARTIAL_PARSE",
      sheetIssue: "sheet-limit", nextPage: limit + 1,
      message: `시트 ${total}개 가운데 앞 ${limit}개만 읽었습니다. 뒤 시트 ${total - limit}개는 ${limit + 1}번째 시트부터 범위를 나눠 요청하세요.`,
    })
    return { pageCount: options?.allSheets ? total : count, pages: new Set(Array.from({ length: count }, (_, i) => i + 1)) }
  }
  const requested = firstPages(spec, MAX_SHEETS + 1, total)
  if (requested.length > MAX_SHEETS) warnings?.push({
    code: "PARTIAL_PARSE",
    sheetIssue: "sheet-limit", nextPage: requested[MAX_SHEETS],
    message: `요청한 시트 가운데 원본 순서로 앞 ${MAX_SHEETS}개만 읽었습니다. ${requested[MAX_SHEETS]}번째 시트부터 범위를 나눠 다시 요청하세요.`,
  })
  return { pageCount: total, pages: new Set(requested.slice(0, MAX_SHEETS)) }
}

/** 통합 문서 하나의 시트 표 글자 예산(ODT 본문 글자 상한과 같은 1,600만 자). 공유 문자열 하나를 칸 여럿이 가리키면 입력은 작아도
 *  표 글이 칸 수만큼 곱으로 커진다(4KB XLSX 칸 1,000개가 1억 자). 예산을 넘는 시트는 그 행에서 표를 자르고 PARTIAL_PARSE 경고 */
export const MAX_SHEET_TEXT = 16 * 1024 * 1024

/** 시트 표 글자 예산의 남은 양: 통합 문서마다 하나를 만들어 시트마다 넘긴다 */
export interface SheetTextBudget {
  left: number
  /** 예산을 넘어 뺀 도형 글 수(sheetShapeTexts) */
  shapeCut?: number
  /** 통합 문서 표 격자 칸 예산(HWP·HWPX 와 같은 claimTableCells). 처음 쓰는 시트가 만든다 */
  cells?: TableCellBudget
  sourceMergeCount?: number
}

/** 표 칸 예산에 걸린 시트 경고의 끝 글. 그 시트의 칸 글 문단을 골라 쓰는 곳(OLE 엑셀 개체)이 이 글로 찾는다 */
export const SHEET_TABLE_REFUSED = "표 대신 칸 글을 문단으로 냈습니다"

/** 열 수 cols 인 표가 칸 예산(MAX_TABLE_CELLS) 안에서 가질 수 있는 행 수 — 열이 200개면 종전 1만 행 그대로, 더 넓으면 그만큼 줄어든다 */
export function sheetRowCap(cols: number): number {
  return Math.floor(MAX_TABLE_CELLS / Math.max(1, cols))
}

export function sheetHeading(name: string, sheetIndex: number): IRBlock {
  return { type: "heading", text: escapeLiteralTags(escapeLiteralDollar(name)), level: 2, pageNumber: sheetIndex + 1 }
}

export function sheetToBlocks(
  sheetName: string,
  rows: Map<number, string[]>,
  maxCol: number,
  merges: ParsedMerge[],
  sheetIndex: number,
  warnings: ParseWarning[],
  keepAnchoredEmptyCols?: boolean,
  textBudget?: SheetTextBudget,
): IRBlock[] {
  const heading = sheetName ? sheetHeading(sheetName, sheetIndex) : undefined
  const blocks: IRBlock[] = heading ? [heading] : []

  function finish(table?: IRTable): IRBlock[] {
    const owner = table ?? heading
    if (!owner || !merges.length) return blocks
    const priorCount = textBudget?.sourceMergeCount ?? 0
    const sourceMerges: SheetMerge[] = []
    for (const m of merges) {
      if (!validSourceMerge(m)) continue
      if (priorCount + sourceMerges.length >= MAX_TABLE_CELLS) {
        warnings.push({
          page: sheetIndex + 1,
          message: `시트 "${sheetName}": 통합 문서 원본 병합 수 상한(${MAX_TABLE_CELLS.toLocaleString("en-US")}개)을 넘어 뒤 병합은 원본 좌표를 싣지 않았습니다`,
          code: "TRUNCATED_TABLE",
        })
        break
      }
      sourceMerges.push(m)
    }
    if (sourceMerges.length) {
      owner.sourceMerges = sourceMerges
      if (textBudget) textBudget.sourceMergeCount = priorCount + sourceMerges.length
    }
    return blocks
  }

  if (rows.size === 0 || maxCol < 0) return finish()

  // 희소 배열의 some·forEach 도 마지막 열까지 빈 자리를 검사한다. XFD 한 칸짜리 행은 실재하는 열만 센다.
  const keepRows: number[] = []
  const used = new Set<number>()
  for (const [r, cells] of rows) {
    let hasValue = false
    for (const key of Object.keys(cells)) {
      if (cells[+key] === "") continue
      hasValue = true
      if (!keepAnchoredEmptyCols) used.add(+key)
    }
    if (hasValue) keepRows.push(r)
  }
  if (!keepRows.length) return finish()
  keepRows.sort((a, b) => a - b)

  // 글 있는 행·열만 표로 편다 — 범위 안의 빈 행·열까지 펼치면 셀 6개짜리 희소 시트(A1~BZ5000)가 5,000행×78열 빈 칸
  // 118만 자가 됐다(#91). keepAnchoredEmptyCols(빈 열 유지 계약)면 열은 종전대로 0 ~ maxCol
  const width = keepAnchoredEmptyCols ? maxCol + 1 : used.size
  const rowCap = sheetRowCap(width)
  // 표 칸 예산(통합 문서 하나): 펼 격자(행 상한 안의 글 있는 행 × 열)가 글 있는 칸의 SPARSE_GRID_RATIO 배를 넘거나 누계가 MAX_TABLE_CELLS 를
  // 넘으면 표를 세우지 않고 칸 글을 문단으로 낸다(HWP·HWPX 표와 같은 규칙). 종전엔 행마다 칸 하나를 열 r % 256 에 둔 시트(칸 7,812개)가
  // 7,812행 × 256열 빈 칸 격자가 됐고 시트마다 곱해졌다(XLSX 163KB 시트 4개 20.5초·RSS 1.7GB). 칸 행을 만들기 전에 묻고, 문단으로 낼 때는
  // 격자 행 상한으로 자르지 않는다(글자 예산 안에서 모든 행)
  let refused: { area: string; filled: number } | undefined
  if (textBudget) {
    const tableRows = Math.min(keepRows.length, rowCap)
    let filled = 0
    for (let i = 0; i < tableRows; i++) {
      const row = rows.get(keepRows[i])!
      for (const key of Object.keys(row)) if (keepAnchoredEmptyCols || row[+key] !== "") filled++
    }
    if (!claimTableCells(textBudget.cells ??= newTableCellBudget(), tableRows * width, filled)) refused = { area: `${tableRows}행 × ${width}열`, filled }
  }
  if (!refused && keepRows.length > rowCap) {
    warnings.push({
      page: sheetIndex + 1,
      message: `시트 "${sheetName}": ${keepRows.length}행 × ${width}열 중 앞 ${rowCap}행만 표로 냈습니다 (표 칸 상한 ${MAX_TABLE_CELLS})`,
      code: "TRUNCATED_TABLE",
    })
    keepRows.length = rowCap
  }
  // 글자 예산: 남은 행·열 칸 글 길이를 행마다 더해 예산을 넘는 행부터 뺀다. 칸 글은 공유 문자열을 가리킬 뿐이라 여기까지는 작다
  if (textBudget) {
    let kept = 0
    for (; kept < keepRows.length; kept++) {
      // 행의 칸 글 길이 합(남은 열 밖 칸은 빈 글이라 행 전체로 잰다: 문단으로 낼 때는 행 상한으로 자르지 않아 행 × 열로 돌면 커진다)
      let len = 0
      const row = rows.get(keepRows[kept])!
      for (const key of Object.keys(row)) len += row[+key].length
      if (len > textBudget.left) break
      textBudget.left -= len
    }
    if (kept < keepRows.length) {
      warnings.push({
        page: sheetIndex + 1,
        message: `시트 "${sheetName}": 통합 문서 표 글자 예산(${MAX_SHEET_TEXT.toLocaleString("en-US")}자)을 넘어 ${keepRows.length}행 가운데 앞 ${kept}행만 표로 냈습니다`,
        code: "PARTIAL_PARSE",
      })
      textBudget.left = 0
      keepRows.length = kept
      if (kept === 0) return finish()
    }
  }
  if (refused) {
    warnings.push({
      page: sheetIndex + 1,
      sheetIssue: "grid",
      message: `시트 "${sheetName}": 표 격자(${refused.area})가 글 있는 칸 ${refused.filled}개의 ${SPARSE_GRID_RATIO}배를 넘거나 통합 문서 표 칸 예산(${MAX_TABLE_CELLS})을 넘어 ${SHEET_TABLE_REFUSED}`,
      code: "TRUNCATED_TABLE",
    })
    for (const row of keepRows) {
      const cells = rows.get(row)!
      for (const key of Object.keys(cells)) {
        const col = +key, text = cells[col]
        if (text !== "") blocks.push({ type: "paragraph", text, pageNumber: sheetIndex + 1, sourceCell: { row, col } })
      }
    }
    return finish()
  }
  // 병합끼리 겹치면(손상 파일) 먼저 나온 병합이 칸을 갖는다: 머리 칸이 이미 덮인 병합은 버리고, 앞 병합 칸에 걸치는 병합은 그 앞까지
  // 줄인다. 칸마다 한 번만 표시하니 병합 수와 무관하게 일이 칸 수에 묶인다(종전엔 시트 전체를 덮는 병합 1,000개가 병합마다
  // 칸 20만 개 키를 만들어 22초였다)
  const keepCols = keepAnchoredEmptyCols ? Array.from({ length: width }, (_, c) => c) : [...used].sort((a, b) => a - b)
  const covered = new Uint8Array(keepRows.length * width) // 칸 번호 = 표 행 × width + 표 열
  const coveredCells: NonNullable<IRTable["coveredCells"]> = []
  const mergeMap = new Map<number, { colSpan: number; rowSpan: number; text: string }>()
  // 남은 행·열 목록은 오름차순이다: 병합마다 목록 전체를 거르면 행마다 병합이 있는 시트가 제곱 시간이었다(16만 행 30초) → 이분 탐색으로 범위만
  const lower = (a: number[], v: number) => { let lo = 0, hi = a.length; while (lo < hi) { const mid = (lo + hi) >> 1; if (a[mid] < v) lo = mid + 1; else hi = mid } return lo }
  for (const m of merges) {
    if (m.r2 < m.r1 || m.c2 < m.c1) continue // 거꾸로 적힌 병합(손상 파일) — span 0 이하 칸은 builder 에서 글이 사라진다
    // 병합이 덮는 표 행 [i0, i1)·표 열 [j0, j1)
    const i0 = lower(keepRows, m.r1), i1 = lower(keepRows, m.r2 + 1)
    const j0 = lower(keepCols, m.c1), j1 = lower(keepCols, m.c2 + 1)
    if (i0 >= i1 || j0 >= j1 || covered[i0 * width + j0]) continue
    let j2 = j0 + 1
    while (j2 < j1 && !covered[i0 * width + j2]) j2++
    let i2 = i0 + 1
    grow: for (; i2 < i1; i2++) for (let j = j0; j < j2; j++) if (covered[i2 * width + j]) break grow
    let text = ""
    for (let i = i0; i < i2; i++) {
      const row = keepRows[i], cells = rows.get(row)!
      for (let j = j0; j < j2; j++) {
        covered[i * width + j] = 1
        const col = keepCols[j], value = cells[col]
        if (!value) continue
        if (!text) text = value
        else if (value !== text && value.trim()) coveredCells.push({ row, col, text: value })
      }
    }
    mergeMap.set(i0 * width + j0, { colSpan: j2 - j0, rowSpan: i2 - i0, text })
  }

  // CellContext[][] → buildTable (2-pass)
  const cellRows: CellContext[][] = []
  for (let ri = 0; ri < keepRows.length; ri++) {
    const cells = rows.get(keepRows[ri])
    const row: CellContext[] = []
    for (let ci = 0; ci < keepCols.length; ci++) {
      const key = ri * width + ci
      const merge = covered[key] ? mergeMap.get(key) : undefined
      if (covered[key] && !merge) continue // 병합 머리가 아닌 덮인 칸
      row.push({ text: merge ? merge.text : cells?.[keepCols[ci]] ?? "", colSpan: merge?.colSpan ?? 1, rowSpan: merge?.rowSpan ?? 1 })
    }
    cellRows.push(row)
  }

  const table = buildTable(cellRows, { keepAnchoredEmptyCols, maxRows: rowCap, maxCols: keepCols.length })
  if (!table.rows) return finish()
  // 표 행·열 → 원본 시트 행·열. buildTable 은 행을 빼지 않고 열은 뒤쪽 빈 열만 자르므로 앞에서부터 표 크기만큼이다
  table.sourceRows = keepRows.slice(0, table.rows)
  table.sourceCols = keepCols.slice(0, table.cols)
  if (coveredCells.length) table.coveredCells = coveredCells
  blocks.push({ type: "table", table, pageNumber: sheetIndex + 1 })
  return finish(table)
}
