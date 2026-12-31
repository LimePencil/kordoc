import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, number, rec } from "./review51-xls.js"

function words(...ns: number[]) {
  const data = Buffer.alloc(ns.length * 2)
  ns.forEach((n, i) => data.writeUInt16LE(n, i * 2))
  return data
}

function formula(row: number, col: number, anchor = 2, shared = false) {
  const cache = Buffer.alloc(8)
  cache.writeDoubleLE(17)
  return rec(6, Buffer.concat([words(row, col, 0), cache, words(shared ? 8 : 0, 0, 0, 5), Buffer.of(2), words(2, anchor)]))
}

function table(flags: number, first = [0, 4], second = [0, 5], lastRow = 2, padding: number[] = []) {
  return rec(0x236, Buffer.concat([words(2, lastRow), Buffer.of(2, 2), words(flags, ...first, ...second), Buffer.from(padding)]))
}

test("BIFF8 데이터 표는 행·열 입력 순서와 생략한 인수를 유지한다", async () => {
  const file = makeXls([
    { name: "행", records: [formula(2, 2), table(4, [1, 1], [0xffff, 0xffff])] },
    { name: "열", records: [formula(2, 2), table(3, [65535, 255], [0, 0], 2, [0, 0])] },
    { name: "둘", records: [formula(2, 2), table(12, [0, 4], [5, 1], 3), number(2, 3, 19), formula(3, 2)] },
    { name: "삭제", records: [formula(2, 2), table(8 | 32, [0, 4], [65535, 65535])] },
  ])
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => [c.raw, c.formula]), [
    [17, "TABLE(B2,)"], [17, "TABLE(,IV65536)"], [17, "TABLE(E1,B6)"],
    [19, undefined], [17, "TABLE(E1,B6)"], [17, "TABLE(E1,#REF!)"],
  ])
})

test("BIFF8 데이터 표의 연결·입력·범위가 잘못되면 저장 값만 남긴다", async () => {
  const start = formula(2, 2)
  const cases = [
    [start], [formula(2, 3, 3), table(0)], [formula(2, 2, 2, true), table(0)],
    [start, table(0, [1, 2])], [start, table(8, [1, 1])], [start, table(8, [0, 4], [2, 2])],
    [start, table(0, [1, 256])], [start, table(16)], [start, table(0, [0, 4], [0, 5], 2, [1, 0])],
    [start, table(0, [0, 4], [0, 5], 3), formula(3, 2, 3)],
    [start, table(0), start, table(0)], [formula(3, 2)],
  ]
  const result = await parse(makeXls(cases.map((records, i) => ({ name: "표" + i, records }))), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => [c.raw, c.formula]), cases.flat().filter(r => r.readUInt16LE(0) === 6).map(() => [17, true]))
})
