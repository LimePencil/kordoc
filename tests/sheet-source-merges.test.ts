import { test } from "node:test"
import assert from "node:assert/strict"
import { parse, type ParseWarning } from "../src/index.js"
import { MAX_TABLE_CELLS } from "../src/table/builder.js"
import { sheetToBlocks } from "../src/xlsx/sheet-blocks.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"
import { label, makeXls, mergeCells } from "./review51-xls.js"

test("BIFF8: 빈 행·열을 뺀 표에서도 원본 병합의 끝 칸과 글 없는 병합을 보존한다", async () => {
  const records = [
    label(1, 3, "금액"), label(2, 1, "내역"), label(9, 0, "합계"),
    ...mergeCells([[1, 2, 3, 4], [9, 9, 0, 8], [20, 21, 4, 6], [30, 30, 0, 256]]),
  ]
  const result = await parse(makeXls([{ name: "명세", records }]))
  assert.ok(result.success)
  const table = result.blocks?.find(b => b.type === "table")?.table
  assert.ok(table)
  assert.equal(result.blocks?.find(b => b.type === "heading")?.sourceMerges, undefined)
  assert.deepEqual(table.sourceRows, [1, 2, 9])
  assert.deepEqual(table.sourceCols, [0, 1, 3])
  assert.equal(table.cells[0][2].rowSpan, 2)
  assert.equal(table.cells[0][2].colSpan, 1)
  assert.equal(table.cells[2][0].colSpan, 3)
  assert.deepEqual(table.sourceMerges, [
    { r1: 1, c1: 3, r2: 2, c2: 4 },
    { r1: 9, c1: 0, r2: 9, c2: 8 },
    { r1: 20, c1: 4, r2: 21, c2: 6 },
  ])
})

test("XLSX: 한 칸짜리 병합과 시트 끝의 빈 병합은 원본 주소만 남기고 잘못된 병합은 싣지 않는다", async () => {
  const rows = `<row r="1">${inlineCell("A1", "값")}</row>`
  const refs = ["A1:A1", "B0:C2", "D4:B2", "E5:E5", "B1:XFE3", "A4:B1048577", "XFC1048576:XFD1048576"]
  const tail = `<mergeCells>${refs.map(ref => `<mergeCell ref="${ref}"/>`).join("")}</mergeCells>`
  const result = await parse(await makeXlsx([{ name: "명세", rows, tail }]))
  const plain = await parse(await makeXlsx([{ name: "명세", rows }]))
  assert.ok(result.success && plain.success)
  assert.equal(result.markdown, plain.markdown)
  assert.equal(plain.blocks?.find(b => b.type === "table")?.table?.sourceMerges, undefined)
  const table = result.blocks?.find(b => b.type === "table")?.table
  assert.ok(table)
  assert.equal(table.rows * table.cols, 1)
  assert.equal(table.cells[0][0].rowSpan, 1)
  assert.equal(table.cells[0][0].colSpan, 1)
  assert.deepEqual(table.sourceMerges, [
    { r1: 0, c1: 0, r2: 0, c2: 0 },
    { r1: 4, c1: 4, r2: 4, c2: 4 },
    { r1: 1_048_575, c1: 16_382, r2: 1_048_575, c2: 16_383 },
  ])
})

test("BIFF8·XLSX: 글 없이 병합만 있는 시트는 표를 만들지 않고 시트 제목에 원본 범위를 싣는다", async () => {
  const name = "빈 양식"
  const xls = makeXls([{ name, records: mergeCells([[1, 2, 3, 4], [5, 5, 1, 1], [9, 9, 0, 8]]) }])
  const tail = '<mergeCells><mergeCell ref="D2:E3"/><mergeCell ref="B6:B6"/><mergeCell ref="A10:I10"/></mergeCells>'
  const xlsx = await makeXlsx([{ name, rows: "", tail }])
  for (const file of [xls, xlsx]) {
    const result = await parse(file)
    assert.ok(result.success)
    assert.deepEqual(result.blocks?.map(b => b.type), ["heading"])
    assert.equal(result.markdown.trim(), "## 빈 양식")
    assert.deepEqual(result.blocks?.[0].sourceMerges, [
      { r1: 1, c1: 3, r2: 2, c2: 4 },
      { r1: 5, c1: 1, r2: 5, c2: 1 },
      { r1: 9, c1: 0, r2: 9, c2: 8 },
    ])
  }
})

test("원본 병합 수가 통합 문서 상한을 넘어도 표 칸의 병합은 유지하고 빠진 원본 범위를 알린다", () => {
  const budget = { left: 100, sourceMergeCount: MAX_TABLE_CELLS - 2 }
  const warnings: ParseWarning[] = []
  const rows = new Map([[0, ["머리"]], [1, ["가", "나"]]])
  const blank = { r1: 4, c1: 0, r2: 4, c2: 1 }
  const header = { r1: 0, c1: 0, r2: 0, c2: 1 }
  const first = sheetToBlocks("앞", rows, 1, [blank], 0, warnings, false, budget)
  assert.deepEqual(first[1].table?.sourceMerges, [blank])
  assert.equal(warnings.length, 0)
  const empty = sheetToBlocks("빈 시트", new Map(), -1, [blank, header], 1, warnings, false, budget)
  assert.deepEqual(empty[0].sourceMerges, [blank])
  const next = sheetToBlocks("뒤", rows, 1, [header], 2, warnings, false, budget)
  assert.equal(next[1].table?.sourceMerges, undefined)
  assert.equal(next[1].table?.cells[0][0].colSpan, 2)
  assert.deepEqual(warnings.map(w => [w.page, w.code]), [[2, "TRUNCATED_TABLE"], [3, "TRUNCATED_TABLE"]])
})
