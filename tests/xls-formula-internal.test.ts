import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, number, rec } from "./review51-xls.js"

function words(...values: number[]) {
  const data = Buffer.alloc(values.length * 2)
  values.forEach((n, i) => data.writeUInt16LE(n, i * 2))
  return data
}

function ref(row: number, index: number, col = 0x4002, suffix = "") {
  const tokens = Buffer.concat([Buffer.of(0x5a), words(index, 4, col), Buffer.from(suffix, "hex")])
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  head.writeDoubleLE(33, 6)
  head.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([head, tokens]))
}

const self = rec(0x01ae, words(3, 0x0401))
const external = rec(0x01ae, Buffer.concat([words(1, 1), Buffer.of(0, 65), words(1), Buffer.of(0, 66)]))
const xti = (...entries: number[][]) => rec(0x0017, words(entries.length, ...entries.flat()))
const table = { name: "영업 '1팀", records: [number(4, 2, 41)] }
const source = { name: "원본", records: [ref(0, 1), ref(1, 1, 0x8002, "1e010003")] }

test("BIFF8 같은 문서의 한 시트 참조는 시트 서수와 따옴표, 상대 축을 보존한다", async () => {
  const missing = { name: "없는 시트", records: [], lbPlyPos: 0xffffffff }
  const file = makeXls([source, missing, table], [external, self, xti([0, 0, 0], [1, 2, 2])])
  const normal = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success && normal.success)
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  assert.deepEqual(sheetCells, [
    { pageNumber: 1, row: 0, col: 0, type: "number", raw: 33, formula: "'영업 ''1팀'!C$5" },
    { pageNumber: 1, row: 1, col: 0, type: "number", raw: 33, formula: "'영업 ''1팀'!$C5+1" },
    { pageNumber: 3, row: 4, col: 2, type: "number", raw: 41 },
  ])
  const selected = await parse(file, { sheetCells: true, pages: 1 })
  assert.ok(selected.success)
  assert.deepEqual(selected.sheetCells?.map(c => c.formula), [true, true])
})

test("BIFF8 삭제된 시트의 좌표를 보존하고 외부 범위 초과·매크로·손상 참조는 추측하지 않는다", async () => {
  const records = Array.from({ length: 8 }, (_, i) => ref(i, i))
  const globals = [external, self, xti(
    [0, 1, 1], [1, 0xffff, 0xffff], [1, 1, 2], [1, 2, 2], [1, 3, 3], [1, 5, 5], [1, 4, 4],
  )]
  const result = await parse(makeXls([
    { ...source, records }, table,
    { name: "매크로", records: [], dt: 1, bofType: 0x40 },
    { name: "누락", records: [], lbPlyPos: 0xffffffff },
    { name: "잘못된시트", records: [], bofType: 0x40 },
  ], globals), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.slice(0, records.length).map(c => [c.raw, c.formula]), records.map((_, i) => [33, i === 1 ? "#REF!C$5" : true]))
})

test("BIFF8 대화상자나 잘린 WsBool이 있으면 해당 시트와 목록 밖 참조를 복원하지 않는다", async () => {
  const globals = [self, self, xti([1, 1, 1], [0, 2, 2], [0, 0, 0])]
  const records = [ref(0, 0), ref(1, 1), ref(2, 2)]
  async function read(...header: Buffer[]) {
    const file = makeXls([{ ...source, records }, { ...table, records: [...header, ...table.records] }], globals)
    const result = await parse(file, { sheetCells: true })
    assert.ok(result.success)
    assert.deepEqual(result.sheetCells?.map(c => c.raw), [33, 33, 33, 41])
    return result.sheetCells?.slice(0, 3).map(c => c.formula)
  }
  const valid = ["'영업 ''1팀'!C$5", "#REF!C$5", "'원본'!C$5"]
  const dialog = rec(0x0081, words(0x10))
  assert.deepEqual(await read(rec(0x0081, words(1))), valid)
  assert.deepEqual(await read(rec(0x0809, words(0x0600, 0x20)), dialog, rec(0x0a)), valid)
  for (const wsBool of [dialog, rec(0x0081, Buffer.of(0)), rec(0x0081, words(0, 0))]) {
    assert.deepEqual(await read(wsBool), [true, true, "'원본'!C$5"])
  }
})

test("BIFF8 잘린 XTI, 중복된 연결 표, 잘못된 주소에는 시트 이름을 붙이지 않는다", async () => {
  const link = xti([0, 0, 0], [0, 1, 1])
  for (const { globals, col } of [
    { globals: [self, rec(0x0017, words(3, 0, 0, 0, 0, 1, 1))] },
    { globals: [self, link, link] },
    { globals: [self, link], col: 0x4100 },
  ]) {
    const records = [ref(0, 1, col)]
    const result = await parse(makeXls([{ ...source, records }, table], globals), { sheetCells: true })
    assert.ok(result.success)
    assert.equal(result.sheetCells?.[0].formula, true)
  }
})

test("BIFF8 공유 표시가 있어도 PtgExp 없이 직접 저장한 완전한 식은 보존한다", async () => {
  const head = Buffer.alloc(22)
  head.writeDoubleLE(12, 6)
  head.writeUInt16LE(8, 14)
  head.writeUInt16LE(9, 20)
  const direct = rec(6, Buffer.concat([head, Buffer.from("44000001c01e020005", "hex")]))
  const result = await parse(makeXls([{ name: "수식", records: [direct] }]), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells, [{ pageNumber: 1, row: 0, col: 0, type: "number", raw: 12, formula: "B1*2" }])
})
