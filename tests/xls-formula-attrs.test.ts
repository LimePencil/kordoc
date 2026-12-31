import assert from "node:assert/strict"
import { test } from "node:test"
import { parse } from "../src/index.js"
import { makeXls, rec } from "./review51-xls.js"

async function formulas(expressions: string[], globals: Buffer[] = []) {
  const records = expressions.map((hex, row) => {
    const tokens = Buffer.from(hex.replaceAll(" ", ""), "hex")
    const head = Buffer.alloc(22)
    head.writeUInt16LE(row)
    head.writeDoubleLE(37, 6)
    head.writeUInt16LE(tokens.length, 20)
    return rec(6, Buffer.concat([head, tokens]))
  })
  const result = await parse(makeXls([{ name: "표", records }], globals), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.raw), expressions.map(() => 37))
  return result.sheetCells?.map(c => c.formula)
}

const condition = "44000000c0 4201a600 17010078 0b" // FILES(A1)="x"
const branches = "19020700 1e0200 19000a00 1e0300 19000300 42030100"

test("구형 NXL의 두 이동 플래그가 모두 0인 IF는 세 분기 위치를 확인한다", async () => {
  const valid = condition + branches
  const invalid = [
    "1d01" + branches, valid.replace("190207", "190206"),
    valid.replace("19000a", "190009"), valid.replace("190003", "190002"),
    valid.replace("19000a", "19080a"), valid.replace("190003", "190803"),
    valid.replace("42030100", "42030400"), valid + "15",
    condition + "19020700 1e0200 19000300 42020100", condition + "19000000",
  ]
  assert.deepEqual(await formulas([valid, ...invalid]), ['IF(FILES(A1)="x",2,3)', ...invalid.map(() => true)])
})

test("구형 함수의 표시 공백을 피연산자·연산자·함수 이름 앞에 보존한다", async () => {
  assert.deepEqual(await formulas([
    "1d01 19400002 17010078 42025400",
    "44000000c0 19400001 42005d00 42025800",
    "44000000c0 1e0100 41ba00 19400001 17010078 19400001 08 15 416c00",
    "1e0100 19400001 1e0200 03",
    "19400001 5a0000000000c0",
    "194000ff".repeat(8) + "1e0100 4201a600",
  ], [rec(0x01ae, Buffer.from("01000104", "hex")), rec(0x0017, Buffer.from("0100000000000000", "hex"))]),
  ['ERROR(TRUE,  "x")', "SET.NAME(A1, DOCUMENTS())", 'SET.VALUE(A1,(GET.WORKSPACE(1) & "x"))', "1+2", "'표'!A1", true])
})
