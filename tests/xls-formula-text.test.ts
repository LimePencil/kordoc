import { describe, it } from "node:test"
import assert from "node:assert/strict"
import { formulaText } from "../src/xls/formula-text.js"

const rgce = (hex: string) => Buffer.from(hex.replaceAll(" ", ""), "hex")
const formula = (hex: string) => formulaText(rgce(hex))

describe("BIFF8 수식 원문", () => {
  it("행·열 절대 참조를 따로 보존하고 범위의 두 끝을 A1 주소로 쓴다", () => {
    assert.equal(formula("44000000c0 4401000140 03 4402001a80 03 44ffffff00 03"), "A1+B$2+$AA3+$IV$65536")
    assert.equal(formula("250000090000800140 19100000"), "SUM($A1:B$10)")
    assert.equal(formula("650000000019c01ac0 62010500"), "AVERAGE(Z1:AA1)")
  })

  it("계산하지 않고 역폴란드식의 순서와 명시한 괄호를 보존한다", () => {
    assert.equal(formula("1e0100 1e0200 03 1e0300 05"), "(1+2)*3")
    assert.equal(formula("1e0100 1e0200 1e0300 05 03"), "1+2*3")
    assert.equal(formula("1e0100 1e0200 1e0300 06 06"), "1/(2/3)")
    assert.equal(formula("1e0100 1e0200 1e0300 07 07 13 14"), "-(1^(2^3))%")
    assert.equal(formula("1e0100 15 1e0200 04 12"), "+((1)-2)")
    assert.equal(formula("1f000000000000e03f 1e0000 06"), "0.5/0")
  })

  it("한글·압축 문자열의 따옴표와 논리값·오류·빈 인자를 보존한다", () => {
    assert.equal(formula("170301 00ac220098b0 170200 22e9 08"), '"가""나"&"""é"')
    assert.equal(formula("1d01 16 1c2a 42030100"), "IF(TRUE,,#N/A)")
    assert.equal(formula("170000 1d00 0e"), '""<>FALSE')
    assert.equal(formula("44000000c0 1e0000 0c 1d00 0b"), "A1>=0=FALSE")
  })

  it("인자 수가 고정된 함수와 가변 함수, 최적화된 조건식을 읽는다", () => {
    assert.equal(formula("44000000c0 1e0a00 42020400 1e0200 411b00"), "ROUND(SUM(A1,10),2)")
    assert.equal(formula("19010000 41dd00"), "TODAY()")
    assert.equal(formula("250000090000c000c0 1702003e30 415a01"), 'COUNTIF(A1:A10,">0")')
    assert.equal(formula("1d01 19020700 1e0200 19080a00 1e0300 19080300 42030100"), "IF(TRUE,2,3)")
    assert.equal(formula("1d01 19020700 1e0200 19080300 42020100"), "IF(TRUE,2)")
    const nested = "1d00 19020700 1e0200 19080300 42020100"
    assert.equal(formula("1d01 19021500 " + nested + " 19080300 42020100"), "IF(TRUE,IF(FALSE,2))")
  })

  it("잘린 토큰을 앞부분만 읽거나 입력을 수정하지 않는다", () => {
    for (const hex of ["17020100ac98b0", "1f000000000000e03f", "44000000c0", "450000090000c000c0", "41dd00", "42000800"]) {
      const bytes = rgce(hex)
      const copy = Buffer.from(bytes)
      for (let n = 0; n < bytes.length; n++) assert.equal(formulaText(bytes.subarray(0, n)), undefined)
      assert.ok(formulaText(bytes))
      assert.deepEqual(bytes, copy)
    }
  })

  it("주소·함수·인자·분기 정보가 불분명하거나 값이 잘못되면 수식을 내지 않는다", () => {
    for (const hex of [
      "0100000000", "4301000000", "4c000000c0", "5a0000000000c0", "c4000000c0", "44000000c1",
      "1e0100 42010480", "1e0100 4201ff00", "1e0100 410400", "1e0100 42020400", "1e0100 42010800 03",
      "1e0100 1e0200", "1e0100 03", "16", "16 13", "1e0100 1910", "1e0100 19080300",
      "1d01 19020500 1e0200 19080300 42020100", "1d01 19020700 1e0200 19080300 42020400",
      "1d02", "1cff", "17010261", "1f000000000000f07f", "1f000000000000f87f",
    ]) assert.equal(formula(hex), undefined, hex)
  })

  it("압축 전 수식 크기와 피연산자·함수 중첩 한도를 넘기면 중단한다", () => {
    assert.equal(formula("1e0100" + "15".repeat(1798)), undefined)
    assert.equal(formula(("17ff00" + "61".repeat(255)).repeat(4) + "42040400"), undefined)
    assert.equal(formula("1e0100".repeat(41) + "03".repeat(40)), undefined)
    assert.ok(formula("1e0100".repeat(40) + "03".repeat(39)))
    assert.equal(formula("1e0100" + "411800".repeat(9)), undefined)
    assert.ok(formula("1e0100" + "411800".repeat(8)))
  })
})
