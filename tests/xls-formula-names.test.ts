import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { formats, makeXls, number, rec } from "./review51-xls.js"

const blank = Buffer.alloc(15)
blank[14] = 1
const lbl = rec(0x0018, blank)

function formula(row: number, hex: string, value?: number) {
  const tokens = Buffer.from(hex.replaceAll(" ", ""), "hex")
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  if (value === undefined) head.set([2, 0, 0x17, 0, 0, 0, 255, 255], 6) // #REF!
  else head.writeDoubleLE(value, 6)
  head.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([head, tokens]))
}

test("BIFF8 빈 이름 참조는 식에 #NAME?를 쓰고 원래 Lbl 번호를 차례로 담는다", async () => {
  const records = [
    formula(0, "4303000000 2302000000 03 6303000000 05"),
    formula(1, "1c1d"),
    formula(2, "4302000000 1e0200 03"),
  ]
  const file = makeXls([{ name: "식", records }], [rec(0x0018), lbl, lbl])
  const normal = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success && normal.success)
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  const cached = { pageNumber: 1, col: 0, type: "error", raw: "#REF!" }
  assert.deepEqual(sheetCells, [
    { ...cached, row: 0, formula: "(#NAME?+#NAME?)*#NAME?", formulaNameIndices: [3, 2, 3] },
    { ...cached, row: 1, formula: "#NAME?" },
    { ...cached, row: 2, formula: "#NAME?+2", formulaNameIndices: [2] },
  ])
})

test("BIFF8 구형 함수와 IF 블록에서 빈 이름의 위치와 번호를 보존한다", async () => {
  const records = [
    formula(0, "1d01 19400001 2302000000 42025400"),
    formula(1, "4301000000 42010100"), formula(2, "41e100"),
    formula(3, "4302000000 1c1d 0b 42010100"), formula(4, "41e100"),
    formula(5, "4302000000 42010100"),
  ]
  const result = await parse(makeXls([{ name: "식", records }], [lbl, lbl]), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => [c.formula, c.formulaNameIndices]), [
    ["ERROR(TRUE, #NAME?)", [2]], ["IF(#NAME?)", [1]], ["END.IF()", undefined],
    [true, undefined], [true, undefined], [true, undefined],
  ])
})

test("BIFF8 잘린 이름·특수 이름·시트 이름과 모호한 식에는 번호도 남기지 않는다", async () => {
  const globals = [0, 3, 4, 8, 14].map(byte => {
    const data = Buffer.from(blank)
    data[byte] ^= 1
    return rec(0x0018, data)
  })
  globals.push(rec(0x0018, blank.subarray(0, 14)), lbl, rec(0x003c, Buffer.of(0)), lbl)
  const records = [
    ...Array.from({ length: 8 }, (_, i) => formula(i, "430" + i + "000000")),
    formula(8, "4309000000"), formula(9, "4308000100"), formula(10, "43080000"),
    formula(11, "4308000000 1c1d 03"), formula(12, "1c1d 4308000000 03"),
    formula(13, "4308000000 1e0200"),
  ]
  const r = await parse(makeXls([
    { name: "식", records },
    { name: "매크로", dt: 1, bofType: 0x40, records: [formula(0, "4308000000")] },
  ], globals), { sheetCells: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.map(c => [c.formula, c.formulaNameIndices]),
    Array.from({ length: records.length + 1 }, () => [true, undefined]))
})

test("BIFF8 뒤 칸의 서식을 위해 수식을 거두면 이름 번호도 함께 거둔다", async () => {
  const records = [formula(0, "4301000000", 31)]
  for (let i = 0; i < 4096; i++) records.push(number(1 + (i >> 6), i % 64, i + 1, 1))
  const file = makeXls([{ name: "식", records }], [lbl, ...formats(["x".repeat(4096)])])
  const r = await parse(file, { sheetCells: true })
  assert.ok(r.success)
  assert.equal(r.warnings?.filter(w => w.sheetIssue === "metadata-limit").length, 1)
  assert.equal(r.sheetCells?.[0].formula, true)
  assert.equal(r.sheetCells?.[0].formulaNameIndices, undefined)
  assert.equal(r.sheetCells?.at(-1)?.raw, 4096)
})
