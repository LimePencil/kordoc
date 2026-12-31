import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { readRoster } from "../src/form/batch.js"
import { redactDocument } from "../src/redact-doc.js"
import { sheetToBlocks } from "../src/xlsx/sheet-blocks.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"
import { label, makeXls, mergeCells } from "./review51-xls.js"

test("CELL: 병합에 가린 글과 수식 결과는 원본 좌표에만 남고 표·명단·가린 문서에 나오지 않는다", async () => {
  const sheet = async (extra: string) => {
    const rows = '<row r="1">' + inlineCell("A1", "성명") + inlineCell("B1", "과정") + inlineCell("C1", "금액") + '</row>'
      + '<row r="2">' + inlineCell("A2", "김하늘") + extra + '</row>'
    const tail = '<mergeCells><mergeCell ref="A2:C2"/></mergeCells>'
    return Uint8Array.from(await makeXlsx([{ name: "명단", rows, tail }])).buffer
  }
  const file = await sheet(inlineCell("B2", "  원문$&lt;sup&gt;  ") + '<c r="C2"><f>6*7</f><v>42</v></c>')
  const result = await parse(file)
  const control = await parse(await sheet(""))
  assert.ok(result.success && control.success)
  const table = result.blocks.find(b => b.table)?.table
  assert.ok(table)
  assert.deepEqual(table.cells, control.blocks.find(b => b.table)?.table?.cells)
  assert.equal(result.markdown, control.markdown)
  assert.deepEqual(await readRoster(file, ".cell"), { columns: ["성명", "과정", "금액"], rows: [["김하늘", "", ""]] })
  assert.doesNotMatch(JSON.stringify(await redactDocument(file)), /원문|42/)
  assert.deepEqual(table.coveredCells, [
    { row: 1, col: 1, text: "  원문\\$\\<sup>  " },
    { row: 1, col: 2, text: "42" },
  ])
})

test("BIFF8: 시작 칸이 비면 첫 값은 표에 쓰고 다른 값은 겹친 병합에서도 좌표마다 한 번만 남긴다", async () => {
  const records = [
    label(3, 2, "대표"), label(7, 1, "별도"), label(7, 5, "대표"), label(7, 7, "별도"),
    ...mergeCells([[0, 9, 0, 8], [0, 9, 0, 8]]),
  ]
  const result = await parse(makeXls([{ name: "표", records }]))
  assert.ok(result.success)
  const table = result.blocks.find(b => b.table)?.table
  assert.ok(table)
  assert.equal(table.cells[0][0].text, "대표")
  assert.doesNotMatch(result.markdown, /별도/)
  assert.deepEqual(table.coveredCells, [{ row: 7, col: 1, text: "별도" }, { row: 7, col: 7, text: "별도" }])
})

test("XLSX: 병합에 가린 글도 첨자 표기 옵션을 따르고 직접 적은 태그는 보존한다", async () => {
  const rows = '<row r="1">' + inlineCell("A1", "면적") + '<c r="B1" t="inlineStr"><is><r><t>&lt;sup&gt;m</t></r>'
    + '<r><rPr><vertAlign val="superscript"/></rPr><t>2</t></r></is></c></row>'
  const tail = '<mergeCells><mergeCell ref="A1:B1"/></mergeCells>'
  const file = await makeXlsx([{ name: "표", rows, tail }])
  for (const scriptTags of [false, true]) {
    const result = await parse(file, { scriptTags })
    assert.ok(result.success)
    const text = scriptTags ? "\\<sup>m<sup>2</sup>" : "\\<sup>m2"
    assert.deepEqual(result.blocks.find(b => b.table)?.table?.coveredCells, [{ row: 0, col: 1, text }])
  }
})

test("머리와 같은 글·공백·글자 예산 밖의 행만 가렸으면 coveredCells를 생략한다", () => {
  const rows = new Map([[0, ["값", "값", " ", ""]], [1, ["초과"]]])
  const blocks = sheetToBlocks("표", rows, 3, [{ r1: 0, c1: 0, r2: 1, c2: 3 }], 0, [], true, { left: 3 })
  const table = blocks.find(b => b.table)?.table
  assert.ok(table)
  assert.deepEqual(table.sourceRows, [0])
  assert.equal(table.coveredCells, undefined)
})
