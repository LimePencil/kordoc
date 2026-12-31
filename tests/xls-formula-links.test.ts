import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, rec } from "./review51-xls.js"

function words(...values: number[]) {
  const bytes = Buffer.alloc(2 * values.length)
  values.forEach((n, i) => bytes.writeUInt16LE(n & 0xffff, 2 * i))
  return bytes
}

function formula(row: number, tokens: Buffer, shared = false) {
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  head.writeDoubleLE(13, 6)
  head.writeUInt16LE(shared ? 8 : 0, 14)
  head.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([head, tokens]))
}

const self = rec(0x01ae, words(3, 0x0401))
const table = (...entries: number[][]) => rec(0x17, words(entries.length, ...entries.flat()))
const ref = (index: number) => Buffer.concat([Buffer.of(0x5a), words(index, 4, 0xc000)])
const area = (index: number) => Buffer.concat([Buffer.of(0x3b), words(index, 1, 6, 0x4001, 0x8002), Buffer.of(0x19, 0x10, 0, 0)])

async function read(records: Buffer[], globals: Buffer[], pages?: number[]) {
  const file = makeXls([
    { name: "봄", records }, { name: "여름", records: [] }, { name: "가'을", records: [] },
  ], globals)
  const result = await parse(file, { sheetCells: true, pages })
  assert.ok(result.success)
  assert.ok(result.sheetCells?.every(c => c.raw === 13))
  return result.sheetCells.map(c => c.formula)
}

test("BIFF8 단일 시트와 연속 시트의 영역은 선택한 시트 전체를 확인한다", async () => {
  const globals = [self, table([0, 2, 2], [0, 0, 2], [0, 2, 0])]
  const cells = [area(0), area(1), ref(1), ref(2), area(1).subarray(0, 10)].map((t, i) => formula(i, t))
  const one = "SUM('가''을'!B$2:$C7)"
  assert.deepEqual(await read(cells, globals), [one, "SUM('봄:가''을'!B$2:$C7)", "'봄:가''을'!A5", "'가''을:봄'!A5", true])
  assert.deepEqual(await read(cells, globals, [1, 3]), [one, true, true, true, true])
})

test("BIFF8 자기 문서의 SupBook이 반복돼도 각 시트 참조와 외부 문서 순번을 보존한다", async () => {
  const external = rec(0x01ae, Buffer.concat([words(1, 5), Buffer.of(0), Buffer.from("a.xls"), words(1), Buffer.of(0, 65)]))
  const globals = [self, rec(0x01ae), self, external, table(
    [0, 1, 1], [2, 2, 2], [2, -1, -1], [3, 0, 0], [1, 1, 1], [4, 1, 1],
  )]
  const cells = [ref(0), area(1), ref(2), ref(3), ref(4), ref(5)].map((t, i) => formula(i, t))
  assert.deepEqual(await read(cells, globals), ["'여름'!A5", "SUM('가''을'!B$2:$C7)", "#REF!A5", "'[1]A'!A5", true, true])
})

test("BIFF8 외부 시트는 저장 경로 없이 외부 통합 문서 순번으로 구분한다", async () => {
  const unicode = (s: string) => Buffer.concat([words(s.length), Buffer.of(1), Buffer.from(s, "utf16le")])
  const external = (name: string) => rec(0x01ae, Buffer.concat([
    words(2), unicode("\x01\x01Cprivate\x03" + name), unicode("영업"), unicode("총'계"),
  ]))
  const globals = [self, external("a.xls"), external("b.xls"), table([1, 0, 1], [2, 1, 1], [2, 2, 2])]
  assert.deepEqual(await read([formula(0, area(0)), formula(1, ref(1)), formula(2, ref(2))], globals),
    ["SUM('[1]영업:총''계'!B$2:$C7)", "'[2]총''계'!A5", true])
  for (const book of [external("a.xls").subarray(4, -1), Buffer.concat([words(1), unicode(" "), unicode(" ")])]) {
    assert.deepEqual(await read([formula(0, ref(0))], [rec(0x01ae, book), table([0, 0, 0])]), [true])
  }
})

test("BIFF8 공유·배열 수식에도 시트 참조를 연결한다", async () => {
  const records: Buffer[] = []
  for (const row of [0, 1]) {
    const tokens = area(0)
    records.push(formula(row, Buffer.concat([Buffer.of(1), words(row, 0)]), !row))
    records.push(rec(row ? 0x0221 : 0x04bc, Buffer.concat([
      words(row, row, 0), row ? Buffer.alloc(6) : Buffer.of(0, 1), words(tokens.length), tokens,
    ])))
  }
  assert.deepEqual(await read(records, [self, table([0, 1, 1])]), Array(2).fill("SUM('여름'!B$2:$C7)"))
})

test("BIFF8 추가 기능의 PtgNameX는 해당 통합 문서의 ExternName 순서로 확인한다", async () => {
  const addIn = rec(0x01ae, words(1, 0x3a01))
  const udf = rec(0x23, Buffer.concat([Buffer.alloc(6), Buffer.of(4, 0), Buffer.from("RATE"), words(2, 0)]))
  const globals = [addIn, rec(0x23), udf, table([0, -2, -2], [0, 0, 0])]
  const call = (index: number, xti = 0) => Buffer.concat([Buffer.of(0x39), words(xti, index, 0), Buffer.of(0x1e, 5, 0, 0x42, 2, 255, 0)])
  const records = [call(2), call(0), call(1), call(3), call(2, 1), call(2).subarray(0, 7)].map((t, i) => formula(i, t))
  assert.deepEqual(await read(records, globals), ["RATE(5)", true, true, true, true, true])
})

test("BIFF8 외부 함수와 DDE 항목은 원본 경로·서버를 제외하고 호출 여부를 구별한다", async () => {
  const book = (count: number, path: string) => rec(0x01ae, Buffer.concat([
    words(count, path.length), Buffer.of(0), Buffer.from(path), count ? Buffer.of(1, 0, 0, 65) : Buffer.alloc(0),
  ]))
  const name = (text: string, dde: boolean) => rec(0x23, Buffer.concat([
    words(dde ? 0x7fe2 : 0, 0, 0), Buffer.of(text.length, 0), Buffer.from(text), dde ? Buffer.alloc(0) : words(0),
  ]))
  const globals = [book(1, "hidden.xls"), name("MYFUNC", false),
    book(0, "server\x03topic"), name("it's,1", true), name("folder/file", true), table([0, -2, -2], [1, -2, -2])]
  const link = (xti: number, index: number) => Buffer.concat([Buffer.of(0x39), words(xti, index, 0)])
  const call = Buffer.of(0x42, 1, 255, 0)
  const records = [Buffer.concat([link(0, 1), call]), link(1, 1), Buffer.concat([link(1, 1), call]), link(1, 2)]
    .map((t, i) => formula(i, t))
  assert.deepEqual(await read(records, globals), ["'[1]'!MYFUNC()", "'[2]'!'it''s,1'", true, true])
})

test("BIFF8 음수 시트 번호는 자기 문서의 XTI 양 끝이 모두 -1일 때만 #REF! 뒤에 좌표를 남긴다", async () => {
  const globals = [self, table([0, -1, -1], [0, -1, 1], [0, 1, -1], [0, -2, -2], [1, -1, -1])]
  const cells = [ref(0), area(0), ref(1), area(2), ref(3), ref(4)].map((t, i) => formula(i, t))
  assert.deepEqual(await read(cells, globals), ["#REF!A5", "SUM(#REF!B$2:$C7)", true, true, true, true])
})

test("BIFF8 전체 시트 목록을 벗어난 단일 시트 참조는 SupBook의 ctab과 무관하게 #REF!와 좌표를 남긴다", async () => {
  const links = table([0, 3, 3], [0, 5, 5], [0, 2, 2], [0, 2, 3], [0, 4, 3])
  const plusOne = Buffer.concat([ref(0), Buffer.of(0x1e, 1, 0, 0x03)])
  const cells = [plusOne, area(1), ref(2), ref(3), ref(4)].map((t, i) => formula(i, t))
  for (const ctab of [4, 1]) {
    const globals = [rec(0x01ae, words(ctab, 0x0401)), links]
    assert.deepEqual(await read(cells, globals), ["#REF!A5+1", "SUM(#REF!B$2:$C7)", "'가''을'!A5", true, true])
    assert.deepEqual(await read(cells, globals, [1, 2]), [true, true, true, true, true])
  }
})

test("BIFF8 외부 이름은 전역과 시트 범위를 구별하고 잘린 정의는 제외한다", async () => {
  const source = rec(0x01ae, Buffer.concat([words(1, 5), Buffer.of(0), Buffer.from("a.xls"), words(3), Buffer.of(0), Buffer.from("A'B")]))
  const name = (scope: number, definition: Buffer) => rec(0x23, Buffer.concat([
    words(0, scope, 0), Buffer.of(4, 0), Buffer.from("Rate"), words(definition.length), definition,
  ]))
  const one = Buffer.concat([Buffer.of(0x3a), words(0, 0, 0, 0)])
  const range = Buffer.concat([Buffer.of(0x3b), words(0, 0, 0, 1, 0, 2)])
  const globals = [source, name(0, range), name(1, one), name(2, one), name(0, range.subarray(0, 9)), table([0, -2, -2])]
  const records = [1, 2, 3, 4].map((index, row) => formula(row, Buffer.concat([Buffer.of(0x59), words(0, index, 0)])))
  assert.deepEqual(await read(records, globals), ["'[1]'!Rate", "'[1]A''B'!Rate", true, true])
})
