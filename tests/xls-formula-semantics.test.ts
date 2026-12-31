import assert from "node:assert/strict"
import { test } from "node:test"
import { formulaText } from "../src/xls/formula-text.js"

// [MS-XLSX] 2.2.2. 출력한 수식을 낮은 우선순위부터 읽어 연산 순서와 함수 인자 수를 복원한다.
// 함수 안의 쉼표는 인자를 나눈다. 괄호 안에서는 참조 합집합이다.
function postfix(text: string): string[] {
  const tokens = text.match(/(?:'(?:''|[^'])*'!)?\$?[A-Z]+\$?\d+|\d+(?:\.\d+)?(?:e[+-]?\d+)?|[A-Z]+|<=|>=|<>|./gs)!
  const levels = [["=", "<>", "<", ">", "<=", ">="], ["&"], ["+", "-"], ["*", "/"], ["^"], ["%"], ["부호"], [","], [" "], [":"]]
  const out: string[] = []
  let at = 0
  function expression(level = 0, argument = false): void {
    const ops = levels[level]
    if (!ops) {
      const token = tokens[at++]
      if (token === "(") {
        expression()
        assert.equal(tokens[at++], ")")
      } else if (tokens[at] === "(") {
        at++
        let count = 1
        expression(0, true)
        while (tokens[at] === ",") {
          at++
          count++
          expression(0, true)
        }
        assert.equal(tokens[at++], ")")
        out.push(token + "/" + count)
      } else out.push(token)
      return
    }
    if (ops[0] === "부호" && (tokens[at] === "+" || tokens[at] === "-")) {
      const sign = tokens[at++]
      expression(level, argument)
      out.push("u" + sign)
      return
    }
    expression(level + 1, argument)
    while (ops.includes(tokens[at]) && !(argument && tokens[at] === ",")) {
      const op = tokens[at++]
      if (op !== "%") expression(level + 1, argument)
      out.push(op)
    }
  }
  expression()
  assert.equal(at, tokens.length, text)
  return out
}

// [MS-XLS] 2.5.198.104. 각 Ptg에 원래의 피연산자·연산을 붙여 두고, 표시용 괄호와 메모리 토큰만 제외한다.
type Ptg = [hex: string, ...meaning: string[]]
const binary: Ptg[] = [
  ["03", "+"], ["04", "-"], ["05", "*"], ["06", "/"], ["07", "^"], ["08", "&"],
  ["09", "<"], ["0a", "<="], ["0b", "="], ["0c", ">="], ["0d", ">"], ["0e", "<>"],
]
const unary: Ptg[] = [["12", "u+"], ["13", "u-"], ["14", "%"], ["15"]]
const refs: Ptg[] = [["0f", " "], ["10", ","], ["11", ":"]]
const number: Ptg = ["1e0200", "2"]
const signed: Ptg = ["1f000000000000f8bf", "1.5", "u-"]
const sheet: Ptg = ["5a010029001a80", "'매출, 1''월'!$AA42"]
const sheets = new Map([[1, "'매출, 1''월'!"]])

function check(...sequence: Ptg[]) {
  const bytes = Buffer.from(sequence.map(([hex]) => hex).join(""), "hex")
  const text = formulaText(bytes, undefined, sheets)
  assert.ok(text, bytes.toString("hex"))
  assert.deepEqual(postfix(text), sequence.flatMap(([, ...meaning]) => meaning), text)
}

test("BIFF8 이항·단항 연산을 양쪽으로 중첩해도 피연산자와 연산 순서가 같다", () => {
  for (const op of binary) {
    for (const inner of binary) {
      check(number, signed, inner, sheet, op)
      check(sheet, number, signed, inner, op)
    }
    for (const u of unary) {
      check(signed, u, sheet, op)
      check(sheet, number, u, op)
      check(number, sheet, op, u)
    }
  }
  for (const u of unary) for (const v of unary) check(signed, u, v)
})

test("BIFF8 참조 연산을 중첩해도 범위·교집합·합집합의 순서가 같다", () => {
  const a: Ptg = ["24000000c0", "A1"], b: Ptg = ["24010001c0", "B2"], c: Ptg = ["24020002c0", "C3"]
  const mem: Ptg = ["291100"]
  for (const op of refs) for (const inner of refs) {
    check(mem, a, b, inner, c, op)
    check(mem, a, b, c, inner, op)
  }
})

test("BIFF8 참조를 값으로 연산해도 합집합의 쉼표가 함수 인자를 나누지 않는다", () => {
  const abs: Ptg = ["411800", "ABS/1"]
  for (const ref of refs) {
    const value: Ptg[] = [["490b00"], ["24000000c0", "A1"], ["24010001c0", "B2"], ref]
    for (const op of binary) {
      check(...value, number, op, abs)
      check(number, ...value, op, abs)
    }
    for (const op of unary) check(...value, op, abs)
    check(...value, number, ["42020400", "SUM/2"])
  }
})

test("BIFF8 범위 연산의 오른쪽 영역을 일반·시트·공유 참조에서 한 덩어리로 묶는다", () => {
  const a = "0000010000c000c0", b = "0300050000c000c0"
  const sum = "1119100000" // PtgRange, PtgAttrSum
  check(["291300"], ["25" + a, "A1", "A2", ":"], ["25" + b, "A4", "A6", ":"], ["11", ":"], ["19100000", "SUM/1"])
  const sheetAreas = Buffer.from("2917003b0100" + a + "3b0100" + b + sum, "hex")
  assert.equal(formulaText(sheetAreas, undefined, sheets), "SUM('매출, 1''월'!A1:A2:('매출, 1''월'!A4:A6))")
  const shared = Buffer.from("290f002cffff00c02d" + b + sum, "hex")
  assert.equal(formulaText(shared, { row: 8, col: 3 }), "SUM(D8:(D12:D14))")
})
