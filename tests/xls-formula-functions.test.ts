import { test } from "node:test"
import assert from "node:assert/strict"
import { formulaText } from "../src/xls/formula-text.js"

const formula = (hex: string) => formulaText(Buffer.from(hex.replaceAll(" ", ""), "hex"))

test("BIFF8 고정 인자 함수는 스택에서 필요한 만큼만 가져온다", () => {
  assert.equal(formula("1e0400 44000000c0 41d300 03"), "4+LENB(A1)")
  assert.equal(formula("1e0100 1e0200 416100 415701"), "DEGREES(ATAN2(1,2))")
  assert.equal(formula("44000000c0 44010000c0 17010059 415f01"), 'DATEDIF(A1,A2,"Y")')
  assert.equal(formula("44000000c0 1e0300 416101"), "NUMBERSTRING(A1,3)")
  assert.equal(formula("1e0100 1e0000 1e0200 1d01 412501"), "NORMDIST(1,0,2,TRUE)")
  assert.equal(formula("1c07 410501"), "ERROR.TYPE(#DIV/0!)")
})

test("BIFF8 가변 인자 함수는 선택 인자와 빈 인자를 보존한다", () => {
  assert.equal(formula("1e0100 42010e00"), "FIXED(1)")
  assert.equal(formula("1e0100 16 1d00 42030e00"), "FIXED(1,,FALSE)")
  assert.equal(formula("1e0100 1e0200 1e0300 42036400"), "CHOOSE(1,2,3)")
  assert.equal(formula("1e0100 250000010000c000c0 42020b00"), "NPV(1,A1:A2)")
  assert.equal(formula("44000000c0 62013100"), "LINEST(A1)")
  assert.equal(formula("17010058 16 17010059 42037b01"), 'RTD("X",,"Y")')
  assert.equal(formula("17010058 24000000c0 17010059 1e0100 42046601"), 'GETPIVOTDATA("X",A1,"Y",1)')
  assert.equal(formula("1e0100".repeat(30) + "421e6901"), "AVERAGEA(" + Array(30).fill("1").join(",") + ")")
})

test("BIFF8 함수 토큰 종류·인자 수·함수 이름을 확인할 수 없으면 복원하지 않는다", () => {
  for (const hex of [
    "1e0100 4201d300", "1e0100 410e00", "1e0100 42010b00", "1e0100 416100",
    "1e0100".repeat(31) + "421f6901", "1e0100".repeat(5) + "42056601",
    "1e0100 41ca00", "1e0100 417c01", "4200ff00", "17010058 4201ff00", "44000000c0 4201ff00",
  ]) assert.equal(formula(hex), undefined, hex)
})

test("BIFF8 구형 고정 GETPIVOTDATA는 범위와 문자열로 된 두 인자만 읽는다", () => {
  const area = "250000010000c000c0"
  const field = "17010058"
  assert.equal(formula(area + field + "416601"), 'GETPIVOTDATA(A1:A2,"X")')
  assert.equal(formula(area + "17010100ac 416601"), 'GETPIVOTDATA(A1:A2,"가")')
  for (const hex of [
    field + area, "1e0100" + field, area + "1e0100", area + field + "15",
    area + field + "17010059 08", area + "16", area, field,
  ]) assert.equal(formula(hex + "416601"), undefined, hex)
  assert.equal(formula(area + field + "410b00"), undefined)
})
