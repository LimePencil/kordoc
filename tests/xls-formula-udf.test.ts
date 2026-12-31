import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, rec } from "./review51-xls.js"

const hex = (value: string) => Buffer.from(value.replaceAll(" ", ""), "hex")

function declaration(name: string, flags = 0x0e, sheet = 0, body = "") {
  const head = Buffer.alloc(15)
  head.writeUInt16LE(flags)
  head[3] = name.length
  head.writeUInt16LE(hex(body).length, 4)
  head.writeUInt16LE(sheet, 8)
  head[14] = Number(flags === 0x0b)
  return rec(0x18, Buffer.concat([head, Buffer.from(name, head[14] ? "utf16le" : "latin1"), hex(body)]))
}

function formula(row: number, value: string, shared = false) {
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  head.writeDoubleLE(7, 6)
  head[14] = shared ? 8 : 0
  const tokens = hex(value)
  head.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([head, tokens]))
}

test("BIFF8 함수 이름은 일반·공유 식의 호출 위치에서만 읽는다", async () => {
  const globals = [rec(0x18), declaration("MyRate"), declaration("_xlfn.IFERROR", 0x0b)]
  const records = [
    formula(0, "2303000000 2302000000 4201ff00 1e0700 4203ff00"),
    formula(1, "0101000000", true), rec(0x04bc, hex("010002000000 0002 0e00 2302000000 2c000001c0 4202ff00")),
    formula(2, "0101000000", true),
  ]
  const file = makeXls([{ name: "계산", records }], globals)
  const normal = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success && normal.success)
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  assert.deepEqual(sheetCells?.map(c => [c.raw, c.formula]), [
    [7, "IFERROR(MyRate(),7)"], [7, "MyRate(B2)"], [7, "MyRate(B3)"],
  ])
})

test("BIFF8 함수 선언이 손상됐거나 이름과 호출 위치가 맞지 않으면 추측하지 않는다", async () => {
  const globals = [
    declaration("MyRate"), declaration("_xlfn.IFERROR", 0x0b), declaration("Price", 0, 0, "1e0100"),
    declaration("Local", 0x0e, 1), declaration("Bad+Name"), declaration("Body", 0x0e, 0, "1e0100"),
    declaration("Ambiguous"), declaration("AMBIGUOUS"), declaration("Macro", 0x08),
  ]
  const tokens = [
    "2301000000", "2301000000 1e0100 03", "2301000000 411800", "1e0100 2301000000 4202ff00",
    "2302000000 1e0100 4202ff00", "4301000000 4201ff00",
    ...globals.slice(2).map((_, i) => Buffer.of(0x23, i + 3, 0, 0, 0).toString("hex") + " 4201ff00"),
  ]
  const file = makeXls([{ name: "계산", records: tokens.map((t, i) => formula(i, t)) }], globals)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), tokens.map(() => true))
})
