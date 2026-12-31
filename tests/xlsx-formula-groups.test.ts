import { it } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXlsx } from "./review46-ooxml.js"

const escape = (s: string) => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;")
const follower = '<f t="shared" si="0"/>'

async function read(...rows: string[]) {
  const file = await makeXlsx(rows.map((rows, i) => ({ name: "시트" + i, rows })))
  const r = await parse(file, { sheetCells: true })
  assert.ok(r.success, r.error)
  assert.ok(r.sheetCells)
  const { sheetCells, ...rest } = r
  assert.deepEqual(rest, await parse(file))
  return sheetCells
}

it("XLSX 공유 수식은 상대 축만 옮기고 시트 이름과 따옴표, 함수명, 정의된 이름, 배열 상수를 보존한다", async () => {
  const master = ` SUM(A1:$Z9,$B1:C$9,$D$3,AA:AB,$D:E,1:$9,'A1''표'!Z2,A1!B1,A1:B2!D5,[2]시트!B3) + LOG10(a1) + A1_표 + 값A1 + _xlfn.FOO(1E3,{"A1",2;3,4}) & "C4""D5" `
  const translated = ` SUM(C4:$Z12,$B4:E$9,$D$3,AC:AD,$D:G,4:$9,'A1''표'!AB5,A1!D4,A1:B2!F8,[2]시트!D6) + LOG10(c4) + A1_표 + 값A1 + _xlfn.FOO(1E3,{"A1",2;3,4}) & "C4""D5" `
  const cells = await read(`<row r="3"><c r="B3"><f t="shared" si="0" ref="B3:D6">${escape(master)}</f><v>5</v></c></row>
    <row r="6"><c r="D6"><f t="shared" si="00"/><v>4.00</v></c></row>`)
  assert.equal(cells[0].formula, master)
  assert.deepEqual(cells[1], { pageNumber: 1, row: 5, col: 3, type: "number", raw: 4, literal: "4.00",
    formula: translated, formulaInfo: { kind: "shared", index: 0 } })
})

it("공유 수식은 같은 시트와 범위 안에서만 원본 식을 찾고 저장한 링크 글과 빈 결과를 유지한다", async () => {
  const cells = await read(`<row><c r="B1" t="str">${follower}<v/></c>
    <c r="A1" t="str"><f t="shared" si="0" ref="A1:B1">HYPERLINK("https://example.com/A1",C1)</f><v>주소</v></c>
    <c r="C1">${follower}</c></row>`, `<row><c r="B1">${follower}<v>1</v></c></row>`)
  assert.deepEqual(cells.map(c => [c.formula, c.raw]), [
    ['HYPERLINK("https://example.com/A1",D1)', ""], ['HYPERLINK("https://example.com/A1",C1)', "주소"],
    [true, null], [true, 1],
  ])
})

it("공유 수식에서 표 이름과 열 이름은 보존하고 밖의 상대 주소만 옮긴다", async () => {
  const master = "A1+Table1[A2]+매출표[분기 합계]+$C2"
  const cells = await read(`<row><c><f t="shared" si="0" ref="A1:B2">${master}</f></c></row>
    <row r="2"><c r="B2">${follower}</c></row>`)
  assert.deepEqual(cells.map(c => c.formula), [master, "B2+Table1[A2]+매출표[분기 합계]+$C3"])
})

it("공유 범위 밖에서 번호와 식이 모두 빠진 칸은 저장 값만 보존한다", async () => {
  const cells = await read(`<row><c><f t="shared" si="0" ref="A1:A2">D1+1</f></c></row>
    <row r="2"><c>${follower}</c></row><row r="3"><c><f t="shared"/><v>42</v></c></row>`)
  assert.deepEqual(cells.map(c => [c.formula, c.raw]), [["D1+1", null], ["D2+1", null], [true, 42]])
})

it("공유 번호 누락·중복이나 잘못된 범위, 해석할 수 없는 수식은 원본만 보존한다", async () => {
  const cases = [
    ['ref="A1:B1"', "A1"], ['si="0"', "A1"], ['si="0" ref="A1:XFE1"', "A1"],
    ['si="0" ref="B1:A1"', "A1"], ['si="0" ref="A1:B1"', "XFD1"],
    ['si="0" ref="A1:B1"', 'A1+"미완성'], ['si="0" ref="A1:B1"', "SUM(A1"],
    ['si="0" ref="A1:B1"', "A1+R[1]"], ['si="0" ref="A1:B1"', "A1+B2[값]"],
    ['si="0" ref="A1:B1"', "A1+R[1]C[2]"], ['si="0" ref="A1:B1"', "A1+Table1[A2"],
  ]
  const cells = await read(...cases.map(([attrs, text]) => `<row><c><f t="shared" ${attrs}>${text}</f><v>0</v></c><c>${follower}</c></row>`),
    `<row><c><f t="shared" si="0" ref="A1:B1">A1</f></c><c>${follower}</c>
      <c><f t="shared" si="0" ref="C1:D1">C1</f></c><c>${follower}</c></row>`)
  assert.deepEqual(cells.filter(c => c.col % 2).map(c => c.formula), Array(cases.length + 2).fill(true))
  assert.deepEqual(cells.filter(c => c.col === 0).map(c => c.formula), [...cases.map(([, text]) => text), "A1"])
})

it("배열 수식은 실제 결과 칸에만 같은 식과 범위를 남기고 다른 수식을 덮지 않는다", async () => {
  const cells = await read(`<row><c><f t="array" ref="A1:XFD1048576">ROW(A1:A2)</f><v>1</v></c>
      <c t="str"><v/></c><c><f>1+1</f><v>2</v></c><c/></row>
    <row r="1048576"><c r="XFD1048576" t="e"><v>#N/A</v></c></row>`)
  assert.deepEqual(cells.map(c => [c.raw, c.formula, c.formulaInfo]), [
    [1, "ROW(A1:A2)", { kind: "array", ref: "A1:XFD1048576" }],
    ["", "ROW(A1:A2)", { kind: "array", ref: "A1:XFD1048576" }],
    [2, "1+1", undefined],
    ["#N/A", "ROW(A1:A2)", { kind: "array", ref: "A1:XFD1048576" }],
  ])
})

it("겹치는 배열이나 첫 칸이 아닌 배열의 빈칸에는 수식을 추정하지 않는다", async () => {
  const cells = await read(`<row><c><f t="array" ref="A1:C1">A2</f></c><c><f t="array" ref="B1:C1">A3</f></c>
    <c><v>2</v></c><c><f t="array" ref="C1:E1">C2</f></c><c><v>3</v></c></row>`)
  assert.deepEqual(cells.map(c => c.formula), ["A2", "A3", undefined, "C2", undefined])
})

it("앞 시트에서 확장한 식보다 뒤 시트의 저장 값을 우선하고 상한을 한 번 알린다", async () => {
  const expr = '"' + "x".repeat(8190) + '"'
  const file = await makeXlsx([
    { name: "배열", rows: `<row><c><f t="array" ref="A1:BZQ1">${expr}</f><v>1</v></c>${"<c><v>2</v></c>".repeat(2044)}</row>` },
    { name: "원본", rows: `<row><c t="str"><v>${"a".repeat(32767)}</v></c><c><v>789</v></c></row>` },
  ])
  const r = await parse(file, { sheetCells: true })
  assert.ok(r.success, r.error)
  assert.ok(r.sheetCells)
  assert.equal(r.sheetCells.length, 2047)
  assert.equal(r.sheetCells[0].formula, expr)
  assert.equal(r.sheetCells[1].formula, expr)
  assert.equal(r.sheetCells[2044].formula, true)
  assert.equal(r.sheetCells.at(-1)?.raw, 789)
  assert.equal(r.warnings?.filter(w => w.sheetIssue === "metadata-limit").length, 1)
})
