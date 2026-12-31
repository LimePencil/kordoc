import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXlsx } from "./review46-ooxml.js"

const sharedStrings = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>처음</t></si><si><t>끝</t></si></sst>'

test("공유 문자열 번호가 잘못된 칸만 위치와 원인을 알리고 원문은 노출하지 않는다", async () => {
  const rows = `<row r="1">
    <c r="A1" t="s"><v>비공개</v></c><c t="s"><f>A2</f><v> 0 </v></c>
    <c t="s"/><c t="s"><v/></c><c t="s"><v>001</v></c>
    <c t="s"><v>99</v></c><c t="s"><v>4294967296</v></c>
  </row>`
  const file = await makeXlsx([{ name: "목록", rows }], { sharedStrings })
  for (const sheetCells of [false, true]) {
    const result = await parse(file, { sheetCells })
    assert.ok(result.success)
    assert.doesNotMatch(JSON.stringify(result), /비공개|4294967296/)
    assert.deepEqual(result.sheetCells?.map(c => [c.row, c.col, c.raw, c.formula]), sheetCells
      ? [[0, 1, "처음", "A2"], [0, 4, "끝", undefined]] : undefined)
    assert.deepEqual(result.warnings, [{
      code: "PARTIAL_PARSE", sheetIssue: "cell", page: 1, row: 1,
      message: '시트 "목록": 공유 문자열에 없는 번호를 가리키는 칸 4개의 글을 읽지 못했습니다',
      sharedStringErrors: [
        { row: 1, col: 1, reason: "invalid" },
        { row: 1, col: 4, reason: "empty" },
        { row: 1, col: 6, reason: "unresolved", index: 99 },
        { row: 1, col: 7, reason: "invalid" },
      ],
    }])
  }
})

test("공유 문자열 표가 없어도 전체 누락 수와 첫 행을 세고 앞 8칸만 보고한다", async () => {
  const cells = '<c t="s"><v>0</v></c>'.repeat(10)
  const rows = `<row r="5">${cells}</row><row r="3"><c r="Z3" t="s"><v>1</v></c></row>`
  const file = await makeXlsx([{ name: "앞", rows }, { name: "뒤", rows }])
  const result = await parse(file, { pages: [2] })
  assert.ok(result.success)
  const warnings = result.warnings?.filter(w => w.sheetIssue === "cell")
  assert.equal(warnings?.length, 1)
  const warning = warnings?.[0]
  assert.equal(warning?.page, 2)
  assert.equal(warning?.row, 3)
  assert.match(warning.message, /칸 11개/)
  assert.deepEqual(warning.sharedStringErrors, Array.from({ length: 8 }, (_, i) =>
    ({ row: 5, col: i + 1, reason: "unresolved", index: 0 })))
})
