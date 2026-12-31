import { test } from "node:test"
import assert from "node:assert/strict"
import { parse, type ParseWarning } from "../src/index.js"
import { MAX_TABLE_CELLS } from "../src/table/builder.js"
import { sheetToBlocks } from "../src/xlsx/sheet-blocks.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"
import { label, makeXls } from "./review51-xls.js"

for (const format of ["XLSX", "XLS"]) {
  test(`${format} 65행 × 65열 대각선 시트는 칸 글 문단마다 원본 주소를 남긴다`, async () => {
    const name = "대각선"
    const values = Array.from({ length: 65 }, (_, i) => `값${i}`)
    const file = format === "XLS"
      ? makeXls([{ name, records: values.map((text, i) => label(i, i, text)) }])
      : await makeXlsx([{ name, rows: values.map((text, i) => {
        const col = ["", "A", "B"][Math.floor(i / 26)] + String.fromCharCode(65 + i % 26)
        return `<row r="${i + 1}">${inlineCell(col + (i + 1), text)}</row>`
      }).join("") }])
    const result = await parse(file)
    assert.ok(result.success)
    assert.ok(result.warnings?.some(w => w.code === "TRUNCATED_TABLE"))
    assert.equal(result.markdown.trim(), ["## 대각선", ...values].join("\n\n"))
    assert.equal(result.blocks[0].sourceCell, undefined)
    const paragraphs = result.blocks.filter(b => b.type === "paragraph")
    assert.equal(paragraphs.length, values.length)
    paragraphs.forEach((b, i) => {
      assert.equal(b.text, values[i])
      assert.deepEqual(b.sourceCell, { row: i, col: i })
    })
  })
}

test("XLSX의 먼 두 칸은 빈 열을 유지할 때만 문단으로 내고 시트 끝 주소를 보존한다", async () => {
  const rows = `<row r="2">${inlineCell("B2", "값")}</row><row r="1048576">${inlineCell("XFD1048576", "값")}</row>`
  const file = await makeXlsx([{ name: "양끝", rows }])
  const compact = await parse(file)
  assert.ok(compact.success)
  const table = compact.blocks.find(b => b.type === "table")?.table
  assert.deepEqual(table?.sourceRows, [1, 1_048_575])
  assert.deepEqual(table?.sourceCols, [1, 16_383])
  assert.ok(compact.blocks.every(b => !b.sourceCell))

  const full = await parse(file, { keepTrailingEmptyCols: true })
  assert.ok(full.success)
  assert.equal(full.blocks.some(b => b.type === "table"), false)
  assert.deepEqual(full.blocks.slice(1).map(b => b.sourceCell), [{ row: 1, col: 1 }, { row: 1_048_575, col: 16_383 }])
})

test("통합 문서 표 칸 예산이 소진돼도 글자 예산 안의 칸만 원본 순서와 주소대로 남긴다", () => {
  const rows = new Map([[20, ["뒤"]], [5, ["가", "", "나"]]])
  const warnings: ParseWarning[] = []
  const budget = { left: 2, cells: { used: MAX_TABLE_CELLS, refused: 0 } }
  const blocks = sheetToBlocks("둘째", rows, 2, [], 1, warnings, false, budget)
  assert.equal(budget.cells.used, MAX_TABLE_CELLS)
  assert.equal(budget.left, 0)
  assert.ok(warnings.some(w => w.code === "PARTIAL_PARSE"))
  assert.deepEqual(blocks.slice(1).map(b => [b.pageNumber, b.text, b.sourceCell]), [
    [2, "가", { row: 5, col: 0 }],
    [2, "나", { row: 5, col: 2 }],
  ])
})
