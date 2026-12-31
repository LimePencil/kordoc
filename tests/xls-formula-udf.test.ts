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

test("BIFF8 함수 범주·배열 플래그와 미래 함수의 #NAME? 정의를 구별한다", async () => {
  const globals = [
    declaration("CustomRate", 0x39e), declaration("_xlfn.IFNA", 0x38b),
    declaration("_xlfn.DAYS", 0x38b, 0, "1c1d"), declaration("_xlfn.IFERROR", 0x0b, 0, "1c1d"),
    declaration("_xlfn.FALSECALL", 0x38b, 0, "1c17"), declaration("InvalidGroup", 0x80e),
  ]
  const records = globals.map((_, i) => formula(i, Buffer.of(0x23, i + 1, 0, 0, 0).toString("hex") + " 1e0300 1e0100 4203ff00"))
  const result = await parse(makeXls([{ name: "계산", records }], globals), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), [
    "CustomRate(3,1)", "_xlfn.IFNA(3,1)", "_xlfn.DAYS(3,1)", "IFERROR(3,1)", true, true,
  ])
})

test("BIFF8 기본 제공 이름의 번호와 전체 이름을 대조하고 정의식 없는 이름도 읽는다", async () => {
  const globals = [
    declaration("\x04", 0x20, 0, "1e0100"), declaration("Print_Area", 0x20, 1, "1e0100"),
    declaration("\x0e", 0x20, 0, "1e0100"), declaration("Unknown", 0x20, 0, "1e0100"),
    declaration("UnitPrice", 0), declaration("Other", 0), declaration("Local", 0, 1), declaration("Bad+Name", 0),
  ]
  const records = globals.map((_, i) => formula(i, Buffer.of(0x43, i + 1, 0, 0, 0).toString("hex")))
  records.push(
    formula(8, "2306000000 1e0300 4202ff00"), formula(9, "4306000000 1e0300 4202ff00"),
    formula(10, "2307000000 4201ff00"), formula(11, "2308000000 4201ff00"),
  )
  const result = await parse(makeXls([{ name: "계산", records }], globals), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), [
    "Database", "Print_Area", true, true, "UnitPrice", "Other", true, true, "Other(3)", true, true, true,
  ])
})
