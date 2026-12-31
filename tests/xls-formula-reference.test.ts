import assert from "node:assert/strict"
import { test } from "node:test"
import { parse } from "../src/index.js"
import { formulaText } from "../src/xls/formula-text.js"
import { makeXls, rec } from "./review51-xls.js"

const hex = (s: string) => Buffer.from(s.replaceAll(" ", ""), "hex")
const text = (s: string, extra?: string) => formulaText(hex(s), undefined, undefined, undefined, extra ? hex(extra) : undefined)
const refs = "24000000c0 24010001c0"
const ranges = "0200 0000000000000000 0100010001000100"
const array = "6000000000000000"
const values = "010100 01000000000000e03f 0202000100ac2200 040100000000000000 102a00000000000000"

test("BIFF8 참조 연산은 메모리 구간과 함수의 인자 경계를 지킨다", () => {
  assert.equal(text("290b00 " + refs + "11"), "A1:B2")
  assert.equal(text("26000000000b00 " + refs + "10 19100000", ranges), "SUM((A1,B2))")
  assert.equal(text("27000000000b00 " + refs + "0f"), "A1 B2")
  assert.equal(text("28000000000b00 " + refs + "10 15"), "(A1,B2)")
  assert.equal(text("291100 " + refs + "10 24020002c0 0f"), "(A1,B2) C3")
  assert.equal(text("26000000000b00 " + refs + "10"), undefined)
  assert.equal(text("26000000000b00 " + refs + "10", ranges.slice(0, -2)), undefined)
  for (const bad of ["290a00 " + refs + "10", "290c00 " + refs + "10 15", "290500 24000000c0", "1e0100 1e0200 11"]) {
    assert.equal(text(bad), undefined)
  }
})

test("BIFF8 손실된 참조는 오류와 원본 시트만 남긴다", () => {
  assert.equal(text("4a00000000 6b0000000000000000 03"), "#REF!+#REF!")
  const sheets = new Map([[1, "'표'!"]])
  const tokens = hex("3c010000000000 5d01000000000000000000 03")
  assert.equal(formulaText(tokens, undefined, sheets), "'표'!#REF!+'표'!#REF!")
  assert.equal(formulaText(tokens), undefined)
  assert.equal(text("4a000000"), undefined)
})

test("BIFF8 CHOOSE의 모든 선택지와 이동 위치를 확인한다", () => {
  const choose = "1e0100 19040200 06000d001400 1e0200 19080a00 1e0300 19080300 42036400"
  assert.equal(text(choose), "CHOOSE(1,2,3)")
  assert.equal(text(choose.replace("06000d001400", "060007000e00")), "CHOOSE(1,2,3)")
  for (const part of ["0600", "0d00", "1400", "0a00", "0300 42", "6400"]) {
    assert.equal(text(choose.replace(part, "0000")), undefined)
  }
})

test("BIFF8 RgbExtra는 배열·메모리 참조의 토큰 순서대로만 소비한다", () => {
  const tokens = "26000000000b00 " + refs + "10 15 " + array + array + "42030400"
  assert.equal(text(tokens, ranges + values + "000000 0201000041"), 'SUM((A1,B2),{0.5,"가""";TRUE,#N/A},{"A"})')
  for (const bad of [undefined, "ffffff", values.slice(0, -2), values + "00", "00000002010002ab", "000000040200000000000000"]) {
    assert.equal(text(array, bad), undefined)
  }
})

test("BIFF8 일반 수식과 배열 수식은 cce 뒤에서 배열 상수를 가져온다", async () => {
  function formula(row: number, tokens: string, extra = "") {
    const head = Buffer.alloc(22)
    head.writeUInt16LE(row)
    head.writeDoubleLE(23, 6)
    head.writeUInt16LE(hex(tokens).length, 20)
    return rec(6, Buffer.concat([head, hex(tokens + extra)]))
  }
  const records = [
    formula(0, array, values), formula(1, "0101000000"),
    rec(0x0221, hex("010001000000 000000000000 0800" + array + values)), formula(2, array),
  ]
  const result = await parse(makeXls([{ name: "표", records }]), { sheetCells: true })
  assert.ok(result.success)
  const expected = '{0.5,"가""";TRUE,#N/A}'
  assert.deepEqual(result.sheetCells?.map(c => c.formula), [expected, expected, true])
  assert.deepEqual(result.sheetCells?.map(c => c.raw), [23, 23, 23])
})
