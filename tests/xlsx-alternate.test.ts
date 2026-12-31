import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXlsx } from "./review46-ooxml.js"

const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
const decl = `xmlns="${ns}" xmlns:x="${ns}" xmlns:m="${mc}" xmlns:e="urn:extension" m:Ignorable="e"`
const alternate = (choice: string, fallback: string) => `<m:AlternateContent><m:Choice Requires="e">${choice}</m:Choice><m:Fallback>${fallback}</m:Fallback></m:AlternateContent>`

async function read(rows: string, opts?: Parameters<typeof makeXlsx>[1]) {
  const result = await parse(await makeXlsx([{ name: "명세", rows }], opts))
  assert.ok(result.success)
  return {
    cells: result.blocks.flatMap(b => b.table?.cells.flat().map(c => c.text) ?? []),
    marks: result.blocks.flatMap(b => b.invisibleText?.map(m => [m.cells, m.reason, m.text]) ?? []),
    partial: result.warnings?.filter(w => w.code === "PARTIAL_PARSE") ?? [],
  }
}

test("XLSX: 공유 문자열과 칸 안의 대체 글·조각·글꼴은 본문과 같은 순서로 읽는다", async () => {
  const run = alternate("<e:display/>", '<x:r><rPr><sz val="1"/></rPr><t>금액</t></x:r>')
  const sharedStrings = `<sst ${decl}><si>${run}<r><t> 합계</t></r></si><si>${alternate("<e:display/>", "<x:t>항목</x:t>")}</si></sst>`
  const rows = `<row ${decl}><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="inlineStr"><is>${run}</is></c></row>`
  const { cells, marks } = await read(rows, { sharedStrings })
  assert.deepEqual(cells, ["금액 합계", "항목", "금액"])
  assert.deepEqual(marks, [["A1", "size", "금액"], ["C1", "size", "금액"]])
})

test("XLSX: 공유 문자열과 행을 묶어 읽을 때도 대체 항목만 한 번 센다", async () => {
  const pad = " ".repeat(1 << 18)
  const sharedStrings = `<sst ${decl}>${pad}${alternate("<x:si><t>확장</t></x:si>", "<si><t>제목</t></si>")}<si><t>금액</t></si></sst>`
  const rows = `${pad}<m:AlternateContent ${decl}><m:Choice Requires="e"><row><c><v>0</v></c></row></m:Choice>
    <m:Fallback><row><c t="s"><v>0</v></c></row></m:Fallback></m:AlternateContent><row><c t="s"><v>1</v></c></row>`
  const { cells, partial } = await read(rows, { sharedStrings })
  assert.deepEqual(cells, ["제목", "금액"])
  assert.deepEqual(partial, [])
})

test("XLSX Strict: 요구한 이름공간을 모두 지원하는 첫 선택지를 쓰고 그 안의 접두사를 보존한다", async () => {
  const strict = "http://purl.oclc.org/ooxml/spreadsheetml/main"
  const sharedStrings = `<s:sst xmlns:s="${strict}" xmlns:m="${mc}" xmlns:e="urn:ext">
    <m:AlternateContent xmlns:x="${strict}">
      <m:Choice Requires="s e"><s:si><s:t>확장</s:t></s:si></m:Choice>
      <m:Choice Requires="s x" xmlns:y="${strict}"><x:si><y:r>${alternate("<e:display/>", "<y:t>선택</y:t>")}</y:r></x:si></m:Choice>
      <m:Choice Requires="s"><s:si><s:t>다음</s:t></s:si></m:Choice>
      <m:Fallback><s:si><s:t>대체</s:t></s:si></m:Fallback>
    </m:AlternateContent>
    <m:AlternateContent><m:Choice Requires="s" xmlns:s="urn:other"><x:si xmlns:x="${strict}"><x:t>제외</x:t></x:si></m:Choice></m:AlternateContent>
    <s:si><s:t>끝</s:t></s:si></s:sst>`
  const { cells } = await read('<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row>', { sharedStrings })
  assert.deepEqual(cells, ["선택", "끝"])
})

for (const prefix of ["", "x:"]) {
  test(`XLSX: 두 분기의 서식 접두사가 ${prefix ? "같아도" : "달라도"} 날짜와 숨은 글에 같은 번호를 쓴다`, async () => {
    const files = { "xl/styles.xml": `<x:styleSheet ${decl}>
      <fonts><font/><font><sz val="1"/></font></fonts>
      <x:cellXfs count="2">${alternate('<x:xf numFmtId="0"/>', `<${prefix}xf numFmtId="0"/>`)}<x:xf fontId="1" numFmtId="14"/></x:cellXfs>
      </x:styleSheet>` }
    const { cells, marks } = await read('<row><c s="0"><v>12</v></c><c s="1"><v>725</v></c></row>', { files })
    assert.deepEqual(cells, ["12", "1901-12-25"])
    assert.deepEqual(marks, [["B1", "size", "1901-12-25"]])
  })
}

test("XLSX: 확장 글꼴이나 서식은 칸의 글꼴 번호에 끼워 넣지 않는다", async () => {
  const files = { "xl/styles.xml": `<styleSheet ${decl}>
    <e:fonts/><fonts><font/><e:font/><x:font><sz val="1"/></x:font></fonts>
    <cellXfs><xf/><e:xf/><x:xf fontId="1"/></cellXfs></styleSheet>` }
  const { marks } = await read('<row><c><v>12</v></c><c s="1"><v>725</v></c></row>', { files })
  assert.deepEqual(marks, [["B1", "size", "725"]])
})

test("XLSX: sheetData 전체를 감싼 대체 내용도 선택된 행만 읽는다", async () => {
  const data = (value: number) => `<sheetData><row><c><v>${value}</v></c></row></sheetData>`
  const files = { "xl/worksheets/sheet1.xml": `<worksheet ${decl}>${alternate(data(1), data(2))}</worksheet>` }
  const { cells } = await read("", { files })
  assert.deepEqual(cells, ["2"])
})

test("XLSX: 대체 서식 수천 개 뒤의 날짜도 끝 번호로 읽는다", async () => {
  const count = 10_000
  const records = alternate('<x:xf numFmtId="0"/>', '<xf numFmtId="0"/>').repeat(count)
  const files = { "xl/styles.xml": `<styleSheet ${decl}><cellXfs>${records}<xf numFmtId="14"/></cellXfs></styleSheet>` }
  const { cells } = await read(`<row><c s="${count}"><v>725</v></c></row>`, { files })
  assert.deepEqual(cells, ["1901-12-25"])
})
