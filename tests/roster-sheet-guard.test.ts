import { test } from "node:test"
import assert from "node:assert/strict"
import { readdir, writeFile } from "node:fs/promises"
import { join } from "node:path"
import { readRoster } from "../src/form/batch.js"
import { markdownToHwpx, parse } from "../src/index.js"
import { call, withRoot } from "./review46-mcp.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"
import { label, makeXls } from "./review51-xls.js"

const current = {
  name: "신청자",
  rows: `<row r="1">${inlineCell("A1", "성명")}${inlineCell("B1", "과정")}</row>
    <row r="2">${inlineCell("A2", "김하늘")}${inlineCell("B2", "회계")}</row>`,
}
const old = { name: "이전", state: "hidden", rows: current.rows.replace("김하늘", "이바다") }
const workbook = async (...sheets: Parameters<typeof makeXlsx>[0]) => Uint8Array.from(await makeXlsx(sheets)).buffer

function missing(ref: string, text: string) {
  return { ...current, rows: current.rows.replace(inlineCell(ref, text), `<c r="${ref}" t="s"><v>99</v></c>`) }
}

for (const [ref, text] of [["A1", "성명"], ["B1", "과정"]]) {
  test(`명단에서 ${ref}의 열 이름만 읽지 못해도 작성을 거절한다`, async () => {
    const file = await workbook(missing(ref, text), old)
    await assert.rejects(readRoster(file, ".cell"), /첫 행.*열 이름/)
    const r = await parse(file)
    assert.ok(r.success)
    assert.equal(r.warnings?.find(w => w.code === "PARTIAL_PARSE")?.row, 1)
  })
}

async function sharedHeader(index?: string) {
  const value = index === undefined ? "" : `<v>${index}</v>`
  const rows = current.rows.replace(inlineCell("A1", "성명"), `<c r="A1" t="s">${value}</c>`)
  const sharedStrings = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>주소</t></si></sst>'
  return Uint8Array.from(await makeXlsx([{ ...current, rows }], { sharedStrings })).buffer
}

for (const index of ["0.5", "0junk"]) {
  test(`공유 문자열 번호 ${index}를 0번 열 이름으로 잘못 읽지 않는다`, async () => {
    const file = await sharedHeader(index)
    const r = await parse(file)
    assert.ok(r.success)
    assert.doesNotMatch(r.markdown, /주소/)
    assert.equal(r.warnings?.find(w => w.code === "PARTIAL_PARSE")?.row, 1)
    await assert.rejects(readRoster(file, ".cell"), /첫 행.*열 이름/)
  })
}

test("공유 문자열 번호 앞의 0은 허용하고 값이 없는 칸은 비워 둔다", async () => {
  for (const index of ["0", "000", undefined]) {
    const roster = await readRoster(await sharedHeader(index), ".cell")
    assert.deepEqual(roster.columns, [index === undefined ? "" : "주소", "과정"])
    assert.equal(roster.warning, undefined)
  }
})

test("명단의 이름 없는 열은 허용하고 데이터 행의 누락만 경고한다", async () => {
  const file = await workbook({ ...current, rows: current.rows.replace(inlineCell("B1", "과정"), "") })
  assert.deepEqual(await readRoster(file, ".cell"), { columns: ["성명", ""], rows: [["김하늘", "회계"]] })
  const damaged = await workbook(missing("B2", "회계"))
  const roster = await readRoster(damaged, ".cell")
  assert.deepEqual(roster.rows, [["김하늘", ""]])
  assert.match(roster.warning ?? "", /일부/)
  const r = await parse(damaged)
  assert.ok(r.success)
  assert.equal(r.warnings?.find(w => w.code === "PARTIAL_PARSE")?.row, 2)
})

test("보이는 첫 시트의 숨긴 행과 뒤 시트의 숨김·누락은 명단 선택을 막지 않는다", async () => {
  const first = { ...current, rows: current.rows.replace('<row r="2"', '<row r="2" hidden="1"') }
  const file = await workbook(first, old, missing("A1", "성명"))
  assert.deepEqual(await readRoster(file, ".cell"), { columns: ["성명", "과정"], rows: [["김하늘", "회계"]] })
})

test("fill_form은 첫 명단이 숨긴 시트라면 다른 명단으로 바꾸거나 출력 폴더를 만들지 않는다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "form.hwpx"), rows_file = join(root, "명단.cell"), output_dir = join(root, "out")
    await writeFile(file_path, new Uint8Array(await markdownToHwpx("| 성명 |  |\n|---|---|\n| 과정 |  |\n")))
    await writeFile(rows_file, new Uint8Array(await workbook(old, current)))
    const r = await call("fill_form", { file_path, rows_file, output_dir, output_format: "hwpx-preserve" })
    assert.ok(r.isError, r.text)
    assert.match(r.text, /숨긴 시트/)
    assert.doesNotMatch(r.text, /이전|김하늘|이바다/)
    await assert.rejects(readdir(output_dir), { code: "ENOENT" })
  })
})

const ns = "urn:schemas-microsoft-com:office:spreadsheet"
const xml = (state: string) => new TextEncoder().encode(`<Workbook xmlns="${ns}" xmlns:ss="${ns}">
  <Worksheet ss:Name="이전"><Table><Row><Cell><Data>성명</Data></Cell></Row>
    <Row><Cell><Data>이바다</Data></Cell></Row></Table>
    <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><Visible>${state}</Visible></WorksheetOptions>
  </Worksheet></Workbook>`).buffer

for (const [format, build] of [
  ["OOXML", () => workbook({ ...old, state: "veryHidden" }, current)],
  ["BIFF8", () => makeXls([
    { name: "이전", state: 1, records: [label(0, 0, "성명"), label(1, 0, "이바다")] },
    { name: "신청자", records: [label(0, 0, "성명"), label(1, 0, "김하늘")] },
  ])],
  ["XML", () => xml("SheetHidden")],
  ["XML SheetVeryHidden", () => xml("SheetVeryHidden")],
] as const) {
  test(`${format} 숨긴 시트의 표는 보존하되 명단으로 쓰지 않는다`, async () => {
    const file = await build()
    await assert.rejects(readRoster(file, ".nxl"), /숨긴 시트/)
    const r = await parse(file)
    assert.ok(r.success)
    assert.match(r.markdown, /이바다/)
    const tables = r.blocks.flatMap(b => b.table ?? [])
    assert.equal(tables[0].sourceSheetHidden, true)
    assert.equal(tables[1]?.sourceSheetHidden, undefined)
  })
}

test("XML에서 보이는 시트로 지정한 명단은 읽는다", async () => {
  assert.deepEqual((await readRoster(xml("SheetVisible"), ".nxl")).rows, [["이바다"]])
})
