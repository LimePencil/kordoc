import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXlsx } from "./review46-ooxml.js"

const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const strict = "http://purl.oclc.org/ooxml/spreadsheetml/main"
const decl = `xmlns:x="${ns}" xmlns:e="urn:extension"`

test("XLSX: 앞 주석의 sheetData 예시는 행·병합을 읽을 때 XML 경고를 만들지 않는다", async () => {
  const files = {
    "xl/worksheets/sheet1.xml": `<!-- <worksheet> --><worksheet xmlns="${ns}"><!-- <sheetData> -->
      <sheetPr><![CDATA[<sheetData/>]]></sheetPr>
      <sheetData><row><c><v>1</v></c></row><row><c><v>2</v></c><c><v>3</v></c></row></sheetData>
      <mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>`,
  }
  const result = await parse(await makeXlsx([{ name: "값", rows: "" }], { files }))
  assert.ok(result.success)
  const table = result.blocks.find(b => b.table)?.table
  assert.deepEqual(table?.cells.map(row => row.map(c => c.text)), [["1", ""], ["2", "3"]])
  assert.deepEqual(table?.sourceMerges, [{ r1: 0, c1: 0, r2: 0, c2: 1 }])
  assert.deepEqual(result.warnings ?? [], [])
})

test("XLSX: 접두사가 섞인 행·칸·병합을 문서 순서대로 읽고 확장 요소는 제외한다", async () => {
  const rows = `<x:row ${decl}><x:c><e:v>99</e:v><x:v>7</x:v></x:c><e:c><v>88</v></e:c><c><v>8</v></c></x:row>
    <row ${decl}><c t="inlineStr"><is><e:t>제외</e:t><x:t>가</x:t></is></c><x:c><v>9</v></x:c></row>`
  const tail = `<mergeCells ${decl}><x:mergeCell ref="D2:E3"/><e:mergeCell ref="A1:B1"/><mergeCell ref="H6:J7"/></mergeCells>`
  const result = await parse(await makeXlsx([{ name: "명세", rows, tail }]))
  assert.ok(result.success)
  const table = result.blocks.find(b => b.type === "table")?.table
  assert.deepEqual(table?.cells.map(row => row.map(c => c.text)), [["7", "8"], ["가", "9"]])
  assert.deepEqual(table?.sourceMerges, [{ r1: 1, c1: 3, r2: 2, c2: 4 }, { r1: 5, c1: 7, r2: 6, c2: 9 }])
})

test("XLSX: 한 칸 주소로 쓴 병합도 빈 시트에 남긴다", async () => {
  const tail = '<mergeCells><mergeCell ref="D2"/><mergeCell ref="D2:"/><mergeCell ref="XFE1"/></mergeCells>'
  const result = await parse(await makeXlsx([{ name: "양식", rows: "", tail }]))
  assert.ok(result.success)
  assert.deepEqual(result.blocks[0].sourceMerges, [{ r1: 1, c1: 3, r2: 1, c2: 3 }])
})

for (const comment of ["", "<!-- 공유 글 -->"]) {
  test(`XLSX: 접두사가 섞인 공유 문자열 번호는 한 시트만 읽어도 같다 (주석 ${comment ? "있음" : "없음"})`, async () => {
    const sharedStrings = `<sst xmlns="${ns}" ${decl}>${comment}
      <si><t>처음</t></si><x:si><t>가</t><x:t>운데</x:t></x:si><si><t>끝</t></si></sst>`
    const sheets = [
      { name: "선택", rows: '<row><c t="s"><v>1</v></c></row>' },
      { name: "나머지", rows: '<row><c t="s"><v>0</v></c><c t="s"><v>2</v></c></row>' },
    ]
    const bytes = await makeXlsx(sheets, { sharedStrings })
    const result = await parse(bytes, { pages: 1 })
    assert.ok(result.success)
    assert.equal(result.blocks[1].table?.cells[0][0].text, "가운데")
    const all = await parse(bytes)
    assert.ok(all.success)
    assert.deepEqual(all.blocks.flatMap(b => b.table?.cells.flat().map(c => c.text) ?? []), ["가운데", "처음", "끝"])
    assert.deepEqual(all.warnings ?? [], [])
  })
}

test("XLSX: 다른 네임스페이스의 si·t는 공유 문자열 번호와 글에 영향을 주지 않는다", async () => {
  const rows = '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row>'
  const sharedStrings = `<sst xmlns="${ns}" ${decl}><e:si><e:t>제외</e:t></e:si>
    <si><e:t>제외</e:t><t>처음</t></si><si xmlns="urn:other"><t>제외</t></si><si><t>끝</t></si></sst>`
  const result = await parse(await makeXlsx([{ name: "확인", rows }], { sharedStrings }))
  assert.ok(result.success)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["처음", "끝"])
})

test("XLSX Strict: 시트와 관계의 접두사가 섞여도 선택한 탭에 맞는 시트를 읽는다", async () => {
  const pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
  const files = {
    "xl/workbook.xml": `<workbook xmlns="${strict}" xmlns:x="${strict}" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships">
      <sheets><x:sheet name="앞" r:id="rId2"/><sheet name="뒤" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${pkg}" xmlns:p="${pkg}">
      <Relationship Id="rId1" Target="worksheets/sheet1.xml"/><p:Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>`,
    "xl/worksheets/sheet2.xml": `<x:worksheet xmlns:x="${strict}"><x:sheetData><x:row><x:c><x:v>42</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
  }
  const result = await parse(await makeXlsx([{ name: "뒤", rows: "<row><c><v>7</v></c></row>" }], { files }), { pages: 1 })
  assert.ok(result.success)
  assert.equal(result.metadata?.pageCount, 2)
  assert.equal(result.blocks[0].text, "앞")
  assert.equal(result.blocks[1].table?.cells[0][0].text, "42")
})

test("XLSX: 확장 요소를 뺀 공유 문자열 번호로 숨은 글을 찾는다", async () => {
  const rows = '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row>'
  const sharedStrings = `<sst xmlns="${ns}" ${decl}><e:si/><x:si><r><rPr><sz val="1"/></rPr><t>숨김</t></r></x:si>
    <si><t>공개</t></si></sst>`
  const result = await parse(await makeXlsx([{ name: "확인", rows }], { sharedStrings }))
  assert.ok(result.success)
  assert.deepEqual(result.blocks.flatMap(b => b.invisibleText?.map(m => [m.cells, m.text]) ?? []), [["A1", "숨김"]])
})

test("XLSX: 이름공간이 없거나 모두 같은 접두사를 쓴 공유 문자열도 읽는다", async () => {
  const sheets = [{ name: "목록", rows: '<row><c t="s"><v>0</v></c></row>' }]
  for (const sharedStrings of [
    '<sst><si><t>값</t></si></sst>',
    `<x:sst xmlns:x="${strict}"><x:si><x:t>값</x:t></x:si></x:sst>`,
  ]) {
    const result = await parse(await makeXlsx(sheets, { sharedStrings }))
    assert.ok(result.success)
    assert.equal(result.blocks[1].table?.cells[0][0].text, "값")
  }
})

test("XLSX: 보이지 않는 글은 본문의 조각·글자·글꼴만 보고 판정한다", async () => {
  const sharedStrings = `<sst xmlns="${ns}" ${decl}><si>
    <e:r><e:rPr><e:sz val="1"/></e:rPr><e:t>확장</e:t></e:r><r><t>공개</t></r></si></sst>`
  const rows = `<row ${decl}>
    <c t="s"><v>0</v></c>
    <c t="inlineStr"><is><r><e:rPr/><x:rPr><e:sz val="12"/><sz val="1"/></x:rPr><e:t>확장</e:t><x:t>작게</x:t></r><r><t>공개</t></r></is></c>
    <c t="inlineStr"><is><r><rPr><e:color rgb="FFFFFF"/></rPr><t>공개</t></r></is></c>
    <c t="inlineStr"><is><r><rPr><e:color rgb="000000"/><x:color rgb="FFFFFF"/></rPr><t>희게</t></r></is></c>
  </row>`
  const result = await parse(await makeXlsx([{ name: "조각", rows }], { sharedStrings }))
  assert.ok(result.success)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["공개", "작게공개", "공개", "희게"])
  assert.deepEqual(result.blocks.flatMap(b => b.invisibleText?.map(m => [m.cells, m.reason, m.text]) ?? []),
    [["B1", "size", "작게"], ["D1", "color", "희게"]])
})

test("XLSX: 조각에 직접 쓴 서식이 없으면 mc:Fallback의 첨자와 글꼴을 함께 읽는다", async () => {
  const rows = '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="s"><v>2</v></c></row>'
  const alt = (fallback: string) => `<mc:AlternateContent>
    <mc:Choice Requires="hs"><x:rPr><x:vertAlign val="superscript"/><hs:extra/></x:rPr></mc:Choice>
    <mc:Fallback><x:rPr>${fallback}</x:rPr></mc:Fallback>
  </mc:AlternateContent>`
  const sub = '<x:vertAlign val="subscript"/><x:sz val="1"/>'
  const sharedStrings = `<x:sst xmlns:x="${ns}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:hs="urn:ext">
    <x:si><x:r><x:t>m</x:t></x:r><x:r>${alt('<x:vertAlign val="superscript"/>')}<x:t>2</x:t></x:r></x:si>
    <x:si><x:r><x:t>H</x:t></x:r><x:r>${alt(sub)}<x:t>3</x:t></x:r></x:si>
    <x:si><x:r>${alt(sub)}<x:rPr><x:vertAlign val="baseline"/></x:rPr><x:t>4</x:t></x:r></x:si>
  </x:sst>`
  const result = await parse(await makeXlsx([{ name: "조각", rows }], { sharedStrings }))
  assert.ok(result.success)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["m<sup>2</sup>", "H<sub>3</sub>", "4"])
  assert.deepEqual(result.blocks.flatMap(b => b.invisibleText?.map(m => [m.cells, m.reason, m.text]) ?? []), [["B1", "size", "3"]])
})
