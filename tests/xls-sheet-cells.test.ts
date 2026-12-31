import { test } from "node:test"
import assert from "node:assert/strict"
import { parse, parseXls } from "../src/index.js"
import { blank, formats, label, makeXls, number, rec } from "./review51-xls.js"

function u16(...values: number[]) {
  const data = Buffer.alloc(2 * values.length)
  values.forEach((n, i) => data.writeUInt16LE(n, 2 * i))
  return data
}
function u32(value: number) {
  const data = Buffer.alloc(4)
  data.writeUInt32LE(value)
  return data
}
function double(value: number) {
  const data = Buffer.alloc(8)
  data.writeDoubleLE(value)
  return data
}
const special = (kind: number, value = 0) => Buffer.of(kind, 0, value, 0, 0, 0, 0xff, 0xff)
const formula = (row: Buffer, col: number, cache: Buffer, tokens = Buffer.alloc(0)) =>
  rec(0x0006, Buffer.concat([row, u16(col, 0), cache, Buffer.alloc(6), u16(tokens.length), tokens]))
const emptyString = rec(0x0207, Buffer.alloc(3))

test("XLS sheetCells는 선택한 시트의 서식·이스케이프 적용 전 값을 보존한다", async () => {
  const xf = rec(0x00e0, Buffer.concat([u16(0, 9), Buffer.alloc(16)]))
  const records = [
    number(4, 2, 45292, 1), number(4, 3, 0.25, 2), label(5, 2, "$<sup>"),
    rec(0x0205, Buffer.concat([u16(6, 2, 0), Buffer.of(0, 0)])),
    rec(0x0205, Buffer.concat([u16(6, 3, 0), Buffer.of(7, 1)])),
    blank(7, 2),
  ]
  const file = makeXls([{ name: "제외", records: [number(1, 0, 5)] }, { name: "선택", records }], [...formats(["yyyy-mm-dd"]), xf])
  const options = { pages: 2, xlsxPercent: true }
  const normal = await parse(file, options)
  const result = await parse(file, { ...options, sheetCells: true })
  assert.ok(result.success && normal.success)
  assert.ok(!("sheetCells" in normal))
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  assert.match(result.markdown, /2024-01-01/)
  assert.match(result.markdown, /25%/)
  assert.deepEqual(sheetCells, [
    { pageNumber: 2, row: 4, col: 2, type: "number", raw: 45292, numberFormat: { id: 164, code: "yyyy-mm-dd" } },
    { pageNumber: 2, row: 4, col: 3, type: "number", raw: 0.25, numberFormat: { id: 9 } },
    { pageNumber: 2, row: 5, col: 2, type: "string", raw: "$<sup>", numberFormat: { id: 0 } },
    { pageNumber: 2, row: 6, col: 2, type: "boolean", raw: false, numberFormat: { id: 0 } },
    { pageNumber: 2, row: 6, col: 3, type: "error", raw: "#DIV/0!", numberFormat: { id: 0 } },
  ])
})

test("BIFF8 수식의 숫자·오류·빈 문자열·결과 누락을 구분하고 알 수 없는 식은 true로 남긴다", async () => {
  const records = [
    formula(u16(0), 1, double(0), Buffer.of(0x1e, 0, 0)),
    formula(u16(1), 1, special(2, 0x17), Buffer.of(0xff)),
    formula(u16(2), 1, special(0)), emptyString,
    formula(u16(3), 1, special(3)),
    formula(u16(4), 1, special(0)),
  ]
  const result = await parseXls(makeXls([{ name: "식", records }]), { sheetCells: true })
  assert.ok(result.success, result.error)
  assert.deepEqual(result.sheetCells, [
    { pageNumber: 1, row: 0, col: 1, type: "number", raw: 0, formula: "0" },
    { pageNumber: 1, row: 1, col: 1, type: "error", raw: "#REF!", formula: true },
    { pageNumber: 1, row: 2, col: 1, type: "string", raw: "", formula: true },
    { pageNumber: 1, row: 3, col: 1, type: "uncached", raw: null, formula: true },
    { pageNumber: 1, row: 4, col: 1, type: "uncached", raw: null, formula: true },
  ])
  assert.ok(result.warnings?.some(w => w.row === 5))
})

test("BIFF8 잘린 XF는 뒤 서식 번호를 당기지 않고 잘린 서식과 잘못된 공유 문자열을 원본으로 내지 않는다", async () => {
  const text = "$<sub>\u0001"
  const sst = rec(0x00fc, Buffer.concat([u32(1), u32(1), u16(text.length), Buffer.of(1), Buffer.from(text, "utf16le")]))
  const truncatedFormat = rec(0x041e, Buffer.concat([u16(165, 5), Buffer.of(0, 48)]))
  const globals = [sst, truncatedFormat, rec(0x00e0, u16(1)), rec(0x00e0, Buffer.concat([u16(0, 165), Buffer.alloc(16)]))]
  const records = [
    rec(0x00fd, Buffer.concat([u16(0, 0, 0), u32(0)])),
    rec(0x00fd, Buffer.concat([u16(0, 1, 0), u32(1)])),
    rec(0x00bd, Buffer.concat([u16(1, 0, 1), u32(103), u16(0), u32(2), u16(1)])),
  ]
  const result = await parse(makeXls([{ name: "표", records }], globals), { sheetCells: true })
  assert.ok(result.success, result.error)
  assert.deepEqual(result.sheetCells, [
    { pageNumber: 1, row: 0, col: 0, type: "string", raw: text },
    { pageNumber: 1, row: 1, col: 0, type: "number", raw: 0.25, numberFormat: { id: 165 } },
    { pageNumber: 1, row: 1, col: 1, type: "number", raw: 0 },
  ])
})

test("BIFF8 유한하지 않은 64비트 값은 표에서 빼고 원본 요청에만 위치와 비트를 남긴다", async () => {
  const value = Buffer.alloc(8)
  value.writeBigUInt64LE(0x7ff800000000003an)
  const file = makeXls([{ name: "값", records: [
    rec(0x203, Buffer.concat([u16(0, 0, 0), value])),
    number(1, 1, -Infinity), formula(u16(2), 2, double(Infinity)), number(3, 0, 0),
  ] }])
  const base = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(base.success && result.success)
  assert.equal(base.sheetCells, undefined)
  assert.equal(base.markdown, result.markdown)
  assert.doesNotMatch(base.markdown, /Infinity|NaN|0x7ff/)
  assert.ok(result.warnings?.some(w => w.sheetIssue === "cell" && w.page === 1 && w.row === 1))
  assert.deepEqual(JSON.parse(JSON.stringify(result.sheetCells)), [
    { pageNumber: 1, row: 0, col: 0, type: "nonfinite", raw: null, bits: "0x7ff800000000003a" },
    { pageNumber: 1, row: 1, col: 1, type: "nonfinite", raw: null, bits: "0xfff0000000000000" },
    { pageNumber: 1, row: 2, col: 2, type: "nonfinite", raw: null, bits: "0x7ff0000000000000", formula: true },
    { pageNumber: 1, row: 3, col: 0, type: "number", raw: 0 },
  ])
})

test("BIFF8 RK·MULRK·NUMBER·수식의 NaN과 무한대만 건너뛰고 정상 값과 열 번호는 남긴다", async () => {
  const row = u16(0)
  const records = [
    rec(0x027e, Buffer.concat([row, u16(0, 0), u32(41 * 4 + 2)])),
    rec(0x027e, Buffer.concat([row, u16(1, 0), u32(0x7ff80000)])),
    rec(0x027e, Buffer.concat([row, u16(2, 0), u32(0x7ff00001)])),
    rec(0x00bd, Buffer.concat([row, u16(3), ...[0xfff00000, 18, 0x7ff80000, 103].flatMap(v => [u16(0), u32(v)]), u16(6)])),
    rec(0x0203, Buffer.concat([row, u16(7, 0), double(Infinity)])),
    rec(0x0006, Buffer.concat([row, u16(8, 0), double(NaN), Buffer.alloc(8)])),
  ]
  const file = makeXls([{ name: "표", records }])
  const r = await parse(file)
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks[1].table?.cells[0].map(c => c.text), ["41", "4", "0.25"])
  assert.deepEqual(r.blocks[1].table?.sourceCols, [0, 4, 6])
  assert.ok(r.warnings?.some(w => w.page === 1 && w.code === "PARTIAL_PARSE"))
})

test("BIFF8의 마지막 열은 계속 IV다", async () => {
  const r = await parse(makeXls([{ name: "표", records: [number(65535, 255, 1), number(65535, 256, 2)] }]))
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks[1].table?.sourceCols, [255])
  assert.deepEqual(r.blocks[1].table?.cells.map(row => row.map(c => c.text)), [["1"]])
})

test("BIFF8 RK·MULRK는 음의 0과 100으로 나눈 값을 그대로 담고 유한하지 않은 칸만 뺀다", async () => {
  const values = [0x7ff80000, 0xc0040001, 0x7ff00001, 0x80000001, 0xfff00000, 0x3ff80000]
  const file = makeXls([{ name: "수", records: [
    rec(0x027e, Buffer.concat([u16(2, 0, 0), u32(0x80000000)])),
    rec(0x00bd, Buffer.concat([u16(2, 1), ...values.flatMap(v => [u16(0), u32(v)]), u16(values.length)])),
  ] }])
  const r = await parse(file, { allSheets: true, sheetCells: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.sheetCells, [
    { pageNumber: 1, row: 2, col: 0, type: "number", raw: -0 },
    { pageNumber: 1, row: 2, col: 2, type: "number", raw: -0.025 },
    { pageNumber: 1, row: 2, col: 4, type: "number", raw: -0 },
    { pageNumber: 1, row: 2, col: 6, type: "number", raw: 1.5 },
  ])
  assert.deepEqual(r.blocks[1].table?.cells[0].map(c => c.text), ["0", "-0.025", "0", "1.5"])
  assert.ok(r.warnings?.some(w => w.sheetIssue === "cell" && w.row === 3))
})
