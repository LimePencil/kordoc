import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, rec } from "./review51-xls.js"

function declaration(wide = true) {
  const name = "_xlfn.IFERROR"
  const head = Buffer.alloc(15)
  head.writeUInt16LE(0x000b)
  head[3] = name.length
  head[14] = Number(wide)
  return Buffer.concat([head, Buffer.from(name, wide ? "utf16le" : "latin1")])
}

function formula(row: number, hex = "1e0100 1e0000 06 1e4900 41e001") {
  const tokens = Buffer.from(hex.replaceAll(" ", ""), "hex")
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  head.writeDoubleLE(73, 6)
  head.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([head, tokens]))
}

test("BIFF8 통합 문서에 선언한 IFERROR는 저장된 값과 별도로 두 인자를 읽는다", async () => {
  for (const wide of [true, false]) {
    const file = makeXls([{ name: "오류", records: [
      formula(0), formula(1, "44000001c0 17010078 41e001 411800"),
    ] }], [rec(0x18, declaration(wide))])
    const normal = await parse(file)
    const result = await parse(file, { sheetCells: true })
    assert.ok(result.success && normal.success)
    const { sheetCells, ...display } = result
    assert.deepEqual(display, normal)
    assert.deepEqual(sheetCells?.map(c => [c.raw, c.formula]), [
      [73, "IFERROR(1/0,73)"], [73, 'ABS(IFERROR(B1,"x"))'],
    ])
  }
})

test("BIFF8 시트 안의 이름이나 손상된 선언만으로 IFERROR를 추측하지 않는다", async () => {
  const valid = declaration()
  const changed = (at: number, byte: number) => {
    const data = declaration()
    data[at] = byte
    return data
  }
  const sheet = { name: "오류", records: [rec(0x18, valid), formula(0)] }
  const malformed = [
    changed(0, 0x0d), changed(2, 1), changed(3, 12), changed(4, 1), changed(8, 1), changed(14, 3),
    changed(15, 65), valid.subarray(0, -1), Buffer.concat([valid, Buffer.of(0)]),
  ]
  for (const globals of [
    [], [rec(0x18, valid), rec(0x3c, Buffer.of(0))], ...malformed.map(data => [rec(0x18, data)]),
  ]) {
    const result = await parse(makeXls([sheet], globals), { sheetCells: true })
    assert.ok(result.success)
    assert.deepEqual(result.sheetCells?.map(c => [c.raw, c.formula]), [[73, true]])
  }
})

test("BIFF8 IFERROR 선언이 있어도 매크로·다른 함수 번호·잘못된 인자 수는 풀지 않는다", async () => {
  const file = makeXls([
    { name: "오류", records: [
      formula(0, "1e0100 41e001"), formula(1, "1e0100 1e0200 42 02 e001"),
      formula(2, "1e0100 1e0200 41fe7f"), formula(3, "1e0100 1e0200 42 02 e081"),
    ] },
    { name: "매크로", dt: 1, bofType: 0x40, records: [formula(0)] },
  ], [rec(0x18, declaration())])
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), [true, true, true, true, true])
})
