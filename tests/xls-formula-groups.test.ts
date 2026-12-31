import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, number, rec } from "./review51-xls.js"

function u16(...values: number[]) {
  const buf = Buffer.alloc(values.length * 2)
  values.forEach((n, i) => buf.writeUInt16LE(n, i * 2))
  return buf
}

const hex = (s: string) => Buffer.from(s.replaceAll(" ", ""), "hex")
const exp = (row: number, col: number) => Buffer.concat([Buffer.of(1), u16(row, col)])
const formula = (row: number, col: number, tokens: Buffer, shared = true, raw: number | Buffer = 17) => {
  const cache = Buffer.alloc(8)
  if (typeof raw === "number") cache.writeDoubleLE(raw)
  else raw.copy(cache)
  return rec(6, Buffer.concat([u16(row, col, 0), cache, u16(shared ? 8 : 0, 0, 0, tokens.length), tokens]))
}

function group(range: [number, number, number, number], tokens: Buffer, uses?: number) {
  const [firstRow, lastRow, firstCol, lastCol] = range
  return rec(uses === undefined ? 0x0221 : 0x04bc, Buffer.concat([
    u16(firstRow, lastRow), Buffer.of(firstCol, lastCol),
    uses === undefined ? Buffer.alloc(6) : Buffer.of(0, uses), u16(tokens.length), tokens,
  ]))
}

test("BIFF8 공유 수식은 실제로 가리킨 칸마다 행·열 오프셋을 풀고 절대 참조를 보존한다", async () => {
  const key = exp(1, 2)
  const records = [
    formula(1, 2, key),
    group([1, 2, 1, 3], hex("4cffffffff 4c0300ff7f 03 4c01001a80 03 2402000400 03"), 2),
    number(2, 1, 18),
    formula(2, 3, key, true, hex("020007000000ffff")),
  ]
  const file = makeXls([{ name: "공유", records }])
  const normal = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success && normal.success)
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  const formulaInfo = { kind: "shared", ref: "B2:D3" }
  assert.deepEqual(sheetCells, [
    { pageNumber: 1, row: 1, col: 2, type: "number", raw: 17, formula: "B1+B$4+$AA3+$E$3", formulaInfo },
    { pageNumber: 1, row: 2, col: 1, type: "number", raw: 18 },
    { pageNumber: 1, row: 2, col: 3, type: "error", raw: "#DIV/0!", formula: "C2+C$4+$AA4+$E$3", formulaInfo },
  ])
})

test("BIFF8 공유 범위 참조 양끝은 서로 독립이고 상대 좌표는 시트 끝에서 순환한다", async () => {
  const file = makeXls([{ name: "합계", records: [
    formula(0, 0, exp(0, 0)), group([0, 1, 0, 0], hex("4cffffffff"), 2),
    formula(1, 0, exp(0, 0)),
    formula(2, 3, exp(2, 3)), group([2, 3, 3, 4], hex("2dffff00000080ffff 19100000"), 2),
    formula(3, 4, exp(2, 3)),
  ] }])
  const r = await parse(file, { sheetCells: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.map(c => c.formula), ["IV65536", "IV1", "SUM($A2:C3)", "SUM($A3:D4)"])
})

test("BIFF8 배열 수식은 한 식을 유지하고 기준 칸 뒤의 문자열과 빈 결과를 구분한다", async () => {
  const file = makeXls([{ name: "배열", records: [
    formula(0, 1, exp(0, 1), false, hex("000000000000ffff")),
    group([0, 0, 1, 2], hex("650000010000c000c0 615300")),
    rec(0x0207, hex("01000100ac")),
    formula(0, 2, exp(0, 1), false, hex("030000000000ffff")),
  ] }])
  const r = await parse(file, { sheetCells: true })
  assert.ok(r.success)
  const formulaInfo = { kind: "array", ref: "B1:C1" }
  assert.deepEqual(r.sheetCells, [
    { pageNumber: 1, row: 0, col: 1, type: "string", raw: "가", formula: "TRANSPOSE(A1:A2)", formulaInfo },
    { pageNumber: 1, row: 0, col: 2, type: "uncached", raw: null, formula: "TRANSPOSE(A1:A2)", formulaInfo },
  ])
  assert.equal(r.warnings, undefined)
})

test("BIFF8 다른 시트·매크로·범위 밖·손상된 공유식과 배열식은 추측하지 않는다", async () => {
  const key = exp(0, 0)
  const one = hex("1e0100")
  const valid = [formula(0, 0, key), group([0, 1, 0, 0], one, 2), formula(1, 0, key)]
  const file = makeXls([
    { name: "정상", records: valid },
    { name: "고립", records: [formula(1, 0, key)] },
    { name: "매크로", dt: 1, bofType: 0x40, records: valid },
    { name: "손상", records: [
      formula(0, 0, key), group([0, 1, 0, 0], one, 2),
      formula(1, 0, key, false), formula(2, 0, key),
      formula(3, 0, exp(3, 0)), group([3, 3, 0, 0], hex("4c000000c1"), 1),
      formula(4, 0, exp(4, 0)), group([4, 4, 0, 0], key, 1),
      formula(5, 0, exp(5, 0), false), group([5, 5, 0, 0], hex("4c000000c0")),
      formula(6, 0, exp(6, 0)), rec(0x04bc, hex("060006000000000103001e01")),
      formula(7, 0, exp(7, 0), false), group([6, 7, 0, 0], one),
      formula(8, 0, exp(8, 0)), group([8, 7, 0, 0], one, 1),
      formula(9, 0, exp(9, 0)), group([9, 9, 0, 0], hex("4301000000"), 1),
      formula(10, 0, exp(10, 0)), group([10, 10, 0, 0], Buffer.alloc(1801, 0x15), 1),
      formula(11, 0, Buffer.concat([exp(11, 0), one])), group([11, 11, 0, 0], one, 1),
      formula(12, 0, exp(12, 0)), group([13, 13, 0, 0], one, 1), formula(13, 0, exp(12, 0)),
      formula(14, 0, exp(14, 0)), group([14, 15, 0, 0], one, 2),
      formula(14, 0, exp(14, 0)), group([14, 15, 0, 0], one, 2), formula(15, 0, exp(14, 0)),
    ] },
  ])
  const r = await parse(file, { sheetCells: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.slice(0, 2).map(c => c.formula), ["1", "1"])
  assert.equal(r.sheetCells?.length, 22)
  for (const c of r.sheetCells!.slice(2)) {
    assert.equal(c.raw, 17)
    assert.equal(c.formula, true)
    assert.equal(c.formulaInfo, undefined)
  }
})

test("BIFF8 배열 수식이 글자 예산을 소진해도 뒤 칸의 저장 값은 남긴다", async () => {
  const key = exp(0, 0)
  const tokens = Buffer.concat([hex("1e0100"), Buffer.alloc(1797, 0x15)])
  const records = [formula(0, 0, key, false), group([0, 4699, 0, 0], tokens)]
  for (let row = 1; row < 4700; row++) records.push(formula(row, 0, key, false))
  records.push(number(4700, 0, 22))
  const r = await parse(makeXls([{ name: "한도", records }]), { sheetCells: true })
  assert.ok(r.success)
  assert.equal(typeof r.sheetCells?.[0].formula, "string")
  assert.equal(r.sheetCells?.[4699].formula, true)
  assert.equal(r.sheetCells?.[4699].raw, 17)
  assert.equal(r.sheetCells?.[4700].raw, 22)
  assert.equal(r.warnings?.filter(w => w.sheetIssue === "metadata-limit").length, 1)
})

test("BIFF8 데이터베이스 함수는 인자 수가 맞을 때만 식을 복원한다", async () => {
  const args = "250000030000000100 1e0200 250000010003000300"
  const r = await parse(makeXls([{ name: "함수", records: [
    formula(0, 0, hex(args + "41eb00"), false),
    formula(1, 0, hex("1e0200 41eb00"), false),
  ] }]), { sheetCells: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.map(c => c.formula), ["DGET($A$1:$B$4,2,$D$1:$D$2)", true])
})
