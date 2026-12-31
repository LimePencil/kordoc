import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, rec } from "./review51-xls.js"

const hex = (value: string) => Buffer.from(value.replaceAll(" ", ""), "hex")

function label(name: string, sheet = 0, wide = true, flags = 0) {
  const data = Buffer.alloc(15)
  data.writeUInt16LE(flags)
  data[3] = name.length
  data.writeUInt16LE(3, 4)
  data.writeUInt16LE(sheet, 8)
  data[14] = Number(wide)
  return Buffer.concat([data, Buffer.from(name, wide ? "utf16le" : "latin1"), hex("1e0700")])
}

function formula(row: number, value: string, shared = false) {
  const data = Buffer.alloc(22)
  data.writeUInt16LE(row)
  data.writeDoubleLE(7, 6)
  data[14] = shared ? 8 : 0
  const tokens = hex(value)
  data.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([data, tokens]))
}

test("BIFF8 이름은 원래 서수를 쓰고 다른 시트의 이름에만 시트명을 붙인다", async () => {
  const globals = [
    rec(0x18), rec(0x18, label("Unit.price", 0, false)), rec(0x18, label("세율", 2)),
    rec(0x18, hex("0000000000000000000000000000 01")),
  ]
  const file = makeXls([
    { name: "계산", records: [formula(0, "2302000000 4303000000 05"), formula(1, "6302000000 4304000000 03")] },
    { name: "기준 '값", records: [formula(0, "4303000000")] },
  ], globals)
  const normal = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success && normal.success)
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  assert.deepEqual(sheetCells?.map(c => [c.raw, c.formula, c.formulaNameIndices]), [
    [7, "Unit.price*'기준 ''값'!세율", undefined], [7, "Unit.price+#NAME?", [4]], [7, "세율", undefined],
  ])
  const selected = await parse(file, { sheetCells: true, pages: 1 })
  assert.ok(selected.success)
  assert.deepEqual(selected.sheetCells?.map(c => c.formula), [true, "Unit.price+#NAME?"])
})

test("BIFF8 공유·배열 식에서 같은 시트의 이름을 보존한다", async () => {
  const records = [
    formula(0, "0100000000", true), rec(0x04bc, hex("000001000000 0002 0500 4301000000")),
    formula(1, "0100000000", true),
    formula(2, "0102000000"), rec(0x0221, hex("020002000000 000000000000 0500 6301000000")),
  ]
  const r = await parse(makeXls([{ name: "명세", records }], [rec(0x18, label("단가", 1))]), { sheetCells: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.map(c => [c.formula, c.formulaInfo?.kind]), [
    ["단가", "shared"], ["단가", "shared"], ["단가", "array"],
  ])
})

test("BIFF8 잘린 이름·잘못된 식별자·특수 이름·같은 범위의 중복 이름은 추측하지 않는다", async () => {
  const labels = [
    label("bad+name"), label("IV65536"), label("r13C5"), label("C256r65536"), label("TRUE"),
    label("끝", 3), label("잘림").subarray(0, -1), label("macro", 0, true, 8), label("hidden", 0, true, 32),
    label("Price"), label("PRICE"), label("Valid", 0, true, 1), label("valid", 1), label("계속"),
  ]
  const globals = [...labels.map(d => rec(0x18, d)), rec(0x003c, Buffer.of(0))]
  const records = labels.map((_, i) => formula(i, Buffer.of(0x43, i + 1, 0, 0, 0).toString("hex")))
  const r = await parse(makeXls([{ name: "계산", records }], globals), { sheetCells: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.map(c => c.formula), [...Array(12).fill(true), "valid", true])
})

test("BIFF8 자기 문서의 전역 XTI를 가리키는 PtgNameX는 유효한 Lbl만 연결한다", async () => {
  const globals = [
    rec(0x01ae, hex("0200 0104")), rec(0x01ae, hex("0100 013a")),
    rec(0x17, hex("0300 0000 feff feff 0000 0100 0100 0100 feff feff")),
    rec(0x18, label("Price")), rec(0x18, label("세율", 2)),
  ]
  const records = [
    "59000001000000 39000002000000 03", "59000000000000", "59000003000000",
    "59010001000000", "59020001000000", "59030001000000", "59000001000100",
  ].map((tokens, i) => formula(i, tokens))
  const file = makeXls([{ name: "계산", records }, { name: "기준", records: [] }], globals)
  const all = await parse(file, { sheetCells: true })
  const selected = await parse(file, { sheetCells: true, pages: 1 })
  assert.ok(all.success && selected.success)
  assert.deepEqual(all.sheetCells?.map(c => c.formula), ["Price+'기준'!세율", ...Array(6).fill(true)])
  assert.deepEqual(selected.sheetCells?.map(c => c.formula), Array(7).fill(true))
})

test("BIFF8 자기 문서의 SupBook 중 ExternName이 붙은 항목만 Lbl 연결을 막는다", async () => {
  const self = rec(0x01ae, hex("0100 0104"))
  const globals = [
    self, self, rec(0x23), self,
    rec(0x17, hex("0300 0000 feff feff 0100 feff feff 0200 feff feff")), rec(0x18, label("Price")),
  ]
  const records = ["59000001000000", "59010001000000", "59020001000000"].map((tokens, i) => formula(i, tokens))
  const result = await parse(makeXls([{ name: "계산", records }], globals), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), ["Price", true, "Price"])
})
