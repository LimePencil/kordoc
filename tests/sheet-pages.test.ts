import { test } from "node:test"
import assert from "node:assert/strict"
import { writeFile } from "node:fs/promises"
import { join } from "node:path"
import { parse } from "../src/index.js"
import { convertFiles } from "../src/cli/convert.js"
import { withRoot } from "./review46-mcp.js"
import { makeXlsx } from "./review46-ooxml.js"
import { makeXls, mergeCells, number } from "./review51-xls.js"
import { xlsx } from "./review56-amp-build.js"

const numbers = Array.from({ length: 144 }, (_, i) => i + 1)
const name = (page: number) => "S" + String(page).padStart(3, "0")

function xml(blank?: number) {
  const ns = "urn:schemas-microsoft-com:office:spreadsheet"
  const body = numbers.map(page => {
    const table = page === blank ? "" : `<Table><Row><Cell><Data ss:Type="Number">${page}</Data></Cell></Row></Table>`
    return `<Worksheet ss:Name="${name(page)}">${table}</Worksheet>`
  })
  return Buffer.from(`<Workbook xmlns="${ns}" xmlns:ss="${ns}">${body.join("")}</Workbook>`)
}

const inputs = {
  XLSX: () => makeXlsx(numbers.map(page => ({ name: name(page), rows: `<row r="1"><c r="A1"><v>${page}</v></c></row>` }))),
  BIFF8: () => makeXls(numbers.map(page => ({ name: name(page), records: [number(0, 0, page)] }))),
  XML: xml,
}

for (const [format, make] of Object.entries(inputs)) {
  test(`${format} 시트 상한은 기본 앞 100개, 범위 지정 시 원본 순서로 고른 100개`, async () => {
    const file = await make()
    const read = async (pages: string | number | number[] | undefined, expected: number[], capped = false) => {
      const progress: number[][] = []
      const r = await parse(file, { pages, onProgress: (n, total) => progress.push([n, total]) })
      assert.ok(r.success, r.error)
      const count = pages === undefined ? 100 : 144
      assert.equal(r.pageCount, count)
      assert.equal(r.metadata?.pageCount, count)
      assert.deepEqual(progress, expected.map(page => [page, count]))
      assert.deepEqual(r.pages?.map(p => p.pageNumber) ?? [], expected)
      assert.deepEqual(r.blocks.filter(b => b.table).map(b => [b.pageNumber, b.table!.cells[0][0].text]), expected.map(p => [p, String(p)]))
      const warnings = r.warnings ?? []
      const caps = warnings.filter(w => w.code === "PARTIAL_PARSE" && /100개/.test(w.message))
      assert.equal(caps.length, capped ? 1 : 0)
      if (capped) {
        assert.equal(caps[0].sheetIssue, "sheet-limit")
        assert.equal(caps[0].nextPage, pages === undefined ? 101 : 144)
      }
      assert.equal(warnings.some(w => /겹치지 않습니다/.test(w.message)), !expected.length)
      if (!expected.length) assert.equal(r.markdown, "")
    }
    await read(undefined, numbers.slice(0, 100), true)
    await read(101, [101])
    await read("101-144", numbers.slice(100))
    await read([144, 101, 100, 1, 101, 145], [1, 100, 101, 144])
    await read("45-999999999", numbers.slice(44))
    await read("144,44-143,44", numbers.slice(43, 143), true)
    await read("145-999999999,9007199254740992", [])
    await read([], [])
    await read(0, [])
  })
}

test("XML 뒤쪽 빈 시트를 고르면 다른 시트 값 없이 원래 번호와 제목만 남긴다", async () => {
  const r = await parse(xml(101), { pages: 101 })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.pages, [{ pageNumber: 101, markdown: "## S101" }])
})

test("BIFF8 뒤 시트가 선택 밖 앞 시트의 BOF를 가리키면 다시 읽지 않는다", async () => {
  const file = makeXls(numbers.map(page => ({
    name: name(page), records: [number(0, 0, page)],
    lbPlyPos: page === 101 ? (_, first) => first : undefined,
  })))
  const r = await parse(file, { pages: "101-102" })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.pages?.map(p => p.pageNumber), [102])
  assert.deepEqual(r.warnings?.map(w => w.page), [101])
})

test("XLSX 뒤 시트들이 같은 파일을 가리키면 고른 시트 가운데 첫 시트만 읽는다", async () => {
  const sheetXml = '<sheetData><row r="1"><c r="A1"><v>37</v></c></row></sheetData>'
  const r = await parse(await xlsx({ sheetCount: 144, sheetXml }), { pages: [144, 101] })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.pages, [{ pageNumber: 101, markdown: "## S101\n\n37" }])
  assert.deepEqual(r.warnings?.map(w => w.page), [144])
})

test("CLI .cell --pages는 100번째 뒤 시트를 원래 번호로 낸다", async () => {
  await withRoot(async dir => {
    const file = join(dir, "자료.cell")
    await writeFile(file, Buffer.from(inputs.BIFF8()))
    const stdout: string[] = []
    assert.equal(await convertFiles([file], { format: "json", silent: true, pages: "144" }, text => stdout.push(text)), true)
    const result = JSON.parse(stdout.join(""))
    assert.equal(result.pageCount, 144)
    assert.deepEqual(result.pages, [{ pageNumber: 144, markdown: "## S144\n\n144" }])
  })
})

test("선택한 숫자 시트가 참조하지 않는 공유 문자열은 열지 않는다", async () => {
  const input = await makeXlsx([
    { name: "문자", rows: '<row r="1"><c r="A1" t="s"><v>0</v></c></row>' },
    { name: "숫자", rows: '<row r="1"><c r="A1"><v>15</v></c></row>' },
  ], { files: { "xl/sharedStrings.xml": '<sst><si><t>잘린 글</t></ss>' } })
  const r = await parse(input, { pages: 2, sheetCells: true })
  assert.ok(r.success, r.error)
  assert.equal(r.warnings, undefined)
  assert.deepEqual(r.sheetCells?.map(c => c.raw), [15])
  const first = await parse(input, { pages: 1 })
  assert.ok(!first.success || first.warnings?.length)
})

test("BIFF8 병합 표와 빈 시트는 본문과 쪽에서 같은 표 형식과 원본 순서를 지킨다", async () => {
  const file = makeXls([
    { name: "숨김", state: 1, records: [number(0, 0, 12), number(1, 0, 34), number(1, 1, 56), ...mergeCells([[0, 0, 0, 1]])] },
    { name: "제외", records: [number(0, 0, 99)] },
    { name: "빈칸", records: [] },
  ])
  for (const tableFormat of [undefined, "gfm"] as const) {
    const r = await parse(file, { pages: [3, 1], tableFormat })
    assert.ok(r.success, r.error)
    assert.equal(r.pages?.length, 2)
    const [first, blank] = r.pages!
    assert.equal(first.pageNumber, 1)
    assert.match(first.markdown, /^## 숨김\n\n/)
    assert.match(first.markdown, tableFormat ? /\| 34 \| 56 \|/ : /colspan="2"/)
    assert.deepEqual(blank, { pageNumber: 3, markdown: "## 빈칸" })
    assert.equal(r.markdown, first.markdown + "\n\n\n## 빈칸")
  }
})

test("XLSX 쪽에도 첨자 옵션을 적용하고 메모 절은 문서 끝에만 낸다", async () => {
  const file = await makeXlsx([{
    name: "단위",
    rows: '<row r="1"><c r="A1" t="inlineStr"><is><r><t>m</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>2</t></r></is></c></row>',
  }], { files: {
    "xl/worksheets/_rels/sheet1.xml.rels": '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>',
    "xl/comments1.xml": '<comments><authors><author>담당</author></authors><commentList><comment ref="A1" authorId="0"><text><t>면적 확인</t></text></comment></commentList></comments>',
  } })
  for (const scriptTags of [true, false]) {
    const r = await parse(file, { scriptTags, memos: true })
    assert.ok(r.success, r.error)
    const sheet = "## 단위\n\n" + (scriptTags ? "m<sup>2</sup>" : "m2")
    assert.deepEqual(r.pages, [{ pageNumber: 1, markdown: sheet }])
    assert.ok(r.markdown.startsWith(sheet + "\n\n---\n\n**메모**"))
    assert.match(r.markdown, /면적 확인/)
  }
})
