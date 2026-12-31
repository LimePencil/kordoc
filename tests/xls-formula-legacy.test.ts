import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXls, rec } from "./review51-xls.js"

function formula(row: number, hex: string, col = 0) {
  const tokens = Buffer.from(hex.replaceAll(" ", ""), "hex")
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  head.writeUInt16LE(col, 2)
  head.writeDoubleLE(42, 6)
  head.writeUInt16LE(tokens.length, 20)
  return rec(6, Buffer.concat([head, tokens]))
}

const start = "44000001c0 1e0100 0b 42010100"
const end = "41e100"

test("BIFF8 일반 시트의 이전 함수·명령은 저장한 결과와 별도로 원문만 보존한다", async () => {
  const records = [
    formula(0, "42009e81"), formula(1, "42003700"), formula(2, "1d00 42015400"),
    formula(3, "24000001c0 1e0200 41ba00 416c00"), formula(4, "1702004869 1e0100 42027680"),
    formula(5, "16 17010058 1d01 4203d781"), formula(6, "42005d00 42015400"),
  ]
  const file = makeXls([{ name: "일반", records }, { name: "매크로", dt: 1, bofType: 0x40, records }])
  const normal = await parse(file)
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success && normal.success)
  const { sheetCells, ...display } = result
  assert.deepEqual(display, normal)
  assert.deepEqual(sheetCells?.map(c => c.raw), Array(records.length * 2).fill(42))
  assert.deepEqual(sheetCells?.map(c => c.formula), [
    "WORKBOOK.PREV()", "RETURN()", "ERROR(FALSE)", "SET.VALUE(B1,GET.WORKSPACE(2))",
    'ALERT("Hi",1)', 'ON.SHEET(,"X",TRUE)', "ERROR(DOCUMENTS())",
    ...records.map(() => true),
  ])
})

test("BIFF8 인자가 하나인 IF와 END.IF는 같은 시트 같은 열에서 앞뒤가 맞을 때만 읽는다", async () => {
  const file = makeXls([
    { name: "첫째", records: [
      formula(0, start), formula(1, start, 1), formula(2, end, 2),
      formula(3, end), formula(4, start), formula(5, end), formula(6, start),
    ] },
    { name: "둘째", records: [formula(7, end), formula(8, end, 1)] },
  ])
  const result = await parse(file, { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), [
    "IF(B1=1)", true, true, "END.IF()", "IF(B1=1)", "END.IF()", true, true, true,
  ])
})

test("BIFF8 미지원 명령·잘못된 인자 수와 함수 종류·불완전한 분기는 보존하지 않는다", async () => {
  const records = [
    "1e0100 42010480", "1e0100 42019e81", "419e81", "42009e01", "42009e81 13",
    "1e0100 4201ba00", "413700", "1e0100 1e0200 42023700", "4200e100",
    "1d01 19020400 42010100", end, "1d01 19080300 42010100", end,
    "16 42010100", end, start + " 15", end, start, end + " 15",
  ].map((tokens, i) => formula(i, tokens))
  const result = await parse(makeXls([{ name: "손상", records }]), { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells?.map(c => c.formula), records.map(() => true))
})

test("BIFF8 매크로 시트 원문은 두 옵션을 모두 켜야 읽고 표시 결과와 일반 시트는 바꾸지 않는다", async () => {
  const records = [
    formula(0, "42003700"), formula(1, "1e0100 1e0200 1e0300 1e0400 4204df80"),
    formula(2, "16 16 16 1e0100 42047f80"), formula(3, "1702005231 42016d80"),
  ]
  const file = makeXls([
    { name: "일반", records }, { name: "매크로", dt: 1, bofType: 0x40, records },
    { name: "불일치", dt: 0, bofType: 0x40, records },
  ])
  const normal = await parse(file)
  const partial = await parse(file, { xlsMacroFormulas: true })
  const cached = await parse(file, { sheetCells: true })
  const r = await parse(file, { sheetCells: true, xlsMacroFormulas: true })
  assert.ok(normal.success && partial.success && cached.success && r.success)
  assert.deepEqual(partial, normal)
  const { sheetCells, ...display } = r
  assert.deepEqual(display, normal)
  assert.deepEqual(cached.sheetCells?.map(c => c.formula), ["RETURN()", ...Array(7).fill(true)])
  assert.deepEqual(sheetCells?.slice(0, 4), cached.sheetCells?.slice(0, 4))
  assert.deepEqual(sheetCells?.slice(4).map(c => [c.pageNumber, c.raw, c.formula]), [
    [2, 42, "RETURN()"], [2, 42, "EDIT.COLOR(1,2,3,4)"], [2, 42, "ROW.HEIGHT(,,,1)"], [2, 42, 'SELECT("R1")'],
  ])
})

test("BIFF8 매크로 원문도 링크·외부 참조·미확인 이름·손상된 명령은 저장 값만 남긴다", async () => {
  const records = [
    "17010058 42016701", "3a000000000000", "39000001000000", "17010058 42011180",
    "170300612f62 42016d80", "4200ffff", "41df80", "42003700 4201df80 13", "1e0100 4202df80",
  ].map((tokens, row) => formula(row, tokens))
  const file = makeXls([{ name: "매크로", dt: 1, bofType: 0x40, records }])
  const r = await parse(file, { sheetCells: true, xlsMacroFormulas: true })
  assert.ok(r.success)
  assert.deepEqual(r.sheetCells?.map(c => [c.raw, c.formula]), records.map(() => [42, true]))
  const normal = await parse(file)
  assert.ok(normal.success)
  assert.equal(r.markdown, normal.markdown)
})
