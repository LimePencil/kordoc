import { test } from "node:test"
import assert from "node:assert/strict"
import JSZip from "jszip"
import { parse } from "../src/index.js"
import { label, makeXls, number, rec } from "./review51-xls.js"

const png = Buffer.from("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000d4944415478da63f8cfc0f01f0005000201a2f6e5d10000000049454e44ae426082", "hex")
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"`
const draw = `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="${rel}"`
const relationship = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${id}" Type="${rel}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ""}/>`
const relationships = (...body: string[]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body.join("")}</Relationships>`
const chart = (name: string) => `<c:chartSpace ${draw}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>${name}</a:t></a:r></a:p></c:rich></c:tx></c:title>
<c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numLit><c:pt idx="0"><c:v>12</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
const frame = (id: string) => `<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="${id}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
const text = (s: string) => `<xdr:sp><xdr:txBody><a:p><a:r><a:t>${s}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
const pic = '<xdr:pic><xdr:blipFill><a:blip r:embed="img"/></xdr:blipFill></xdr:pic>'

async function xlsx(objects: string) {
  const zip = new JSZip()
  zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.file("xl/workbook.xml", `<workbook ${ns}><sheets><sheet name="표" sheetId="1" r:id="s"/></sheets></workbook>`)
  zip.file("xl/_rels/workbook.xml.rels", relationships(relationship("s", "worksheet", "worksheets/s.xml")))
  zip.file("xl/worksheets/s.xml", `<worksheet ${ns}><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData><drawing r:id="d"/></worksheet>`)
  zip.file("xl/worksheets/_rels/s.xml.rels", relationships(relationship("d", "drawing", "../drawings/d.xml"),
    relationship("e", "drawing", "../drawings/e.xml", true)))
  zip.file("xl/drawings/d.xml", `<xdr:wsDr ${draw}><xdr:twoCellAnchor><xdr:grpSp>${objects}</xdr:grpSp></xdr:twoCellAnchor></xdr:wsDr>`)
  zip.file("xl/drawings/e.xml", `<xdr:wsDr ${draw}>${text("외부 도형")}</xdr:wsDr>`)
  zip.file("xl/drawings/_rels/d.xml.rels", relationships(relationship("img", "image", "../media/a.png"),
    relationship("c", "chart", "../charts/c.xml"), relationship("f", "chart", "../charts/f.xml"),
    relationship("e", "chart", "../charts/e.xml", true), relationship("outside", "image", "../media/a.png", true)))
  zip.file("xl/media/a.png", png)
  for (const [id, name] of [["c", "판매량"], ["f", "대체 차트"], ["e", "외부 차트"]]) zip.file(`xl/charts/${id}.xml`, chart(name))
  return zip.generateAsync({ type: "arraybuffer" })
}

test("XLSX 그룹의 글, 그림, 차트를 그린 순서대로 한 번만 읽고 외부 관계는 열지 않는다", async () => {
  const objects = text("먼저") + pic + `<mc:AlternateContent><mc:Choice Requires="c">${frame("c")}</mc:Choice><mc:Fallback>${frame("f")}</mc:Fallback></mc:AlternateContent>`
    + frame("e") + text("나중")
  const file = await xlsx(objects)
  const r = await parse(file, { charts: true, xlsxImages: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.slice(2).map(b => b.type === "table" ? "차트" : b.text), ["먼저", "image_001.png", "차트", "나중"])
  assert.match(r.markdown, /판매량/)
  assert.doesNotMatch(r.markdown, /대체 차트|외부/)
  assert.deepEqual((await parse(file, { charts: true, layoutTables: "keep" })).blocks.slice(2).map(b => b.text), ["먼저", "나중"])
})

test("XLSX 도형의 그림 채우기와 글 속 줄바꿈을 보존하고 같은 파일의 바이트만 공유한다", async () => {
  const shape = `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="상자" descr="표지"/></xdr:nvSpPr>
    <xdr:spPr><a:blipFill><a:blip r:embed="img"/></a:blipFill></xdr:spPr>
    <xdr:txBody><a:p><a:r><a:t>첫 줄</a:t></a:r><a:br/><a:r><a:t>$둘째</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
  const file = await xlsx(shape + pic + shape.replace('embed="img"', 'embed="outside"'))
  const r = await parse(file, { xlsxImages: true, imageAlt: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.slice(2).map(b => b.text), ["image_001.png", "첫 줄\n\\$둘째", "image_001.png", "첫 줄\n\\$둘째"])
  assert.equal(r.blocks[2].alt, "표지")
  assert.deepEqual(r.images?.map(i => Buffer.from(i.data)), [png])
  assert.equal(r.warnings?.filter(w => w.code === "SKIPPED_IMAGE").length, 1)
  assert.equal((await parse(file, { xlsxImages: true, images: false })).images, undefined)
  assert.deepEqual((await parse(file)).blocks.slice(2).map(b => b.text), ["첫 줄\n\\$둘째", "첫 줄\n\\$둘째"])
})

function words(...values: number[]) {
  const b = Buffer.alloc(values.length * 2)
  values.forEach((v, i) => b.writeUInt16LE(v, i * 2))
  return b
}
const obj = (ot: number, id: number) => rec(0x005d, Buffer.concat([words(0x15, 0x12, ot, id), Buffer.alloc(18)]))
const txo = (s: string, flags = 0) => [rec(0x01b6, words(flags, 0, 0, 0, 0, s.length, 16, 0, 0)),
  rec(0x003c, Buffer.concat([Buffer.of(1), Buffer.from(s, "utf16le")])), rec(0x003c, Buffer.alloc(16))]
const art = (flags: number, type: number, ...parts: Buffer[]) => {
  const buffer = Buffer.concat(parts)
  return Buffer.concat([words(flags, type, buffer.length, 0), buffer])
}

test("BIFF8 그림과 차트 뒤의 레이블·그룹 상자 글이 앞서지 않고 숨긴 입력은 제외한다", async () => {
  const blip = art(0x6e00, 0xf01e, Buffer.alloc(16), Buffer.of(255), png)
  const entry = art(0x62, 0xf007, Buffer.of(6, 6), Buffer.alloc(18), words(blip.length, 0, 1, 0, 0, 0, 0, 0), blip)
  const globals = rec(0xeb, art(15, 0xf000, art(0x1f, 0xf001, entry)))
  const shape = (id: number, image = false) => art(15, 0xf004, art(2, 0xf00a, words(id, 0, 0xa00, 0)),
    image ? art(0x13, 0xf00b, words(0x4104, 1, 0)) : Buffer.alloc(0), art(0, 0xf011))
  const tail = shape(1026)
  const dg = art(15, 0xf002, art(15, 0xf003, shape(1025, true), tail))
  const file = makeXls([{ name: "표", records: [number(0, 0, 7), rec(0xec, dg.subarray(0, -tail.length)), obj(8, 1),
    rec(0xec, tail), obj(5, 2), rec(0x0809, words(0x600, 0x20, 0, 0, 0, 0, 0, 0)),
    rec(0x100d, Buffer.concat([words(0, 0x102), Buffer.from("분포", "utf16le")])), rec(0xa),
    obj(6, 3), ...txo("안내"), obj(14, 4), ...txo("구분"), obj(19, 5), ...txo("항목"), obj(6, 6), ...txo("비공개", 0x8000),
  ] }], [globals])
  const r = await parse(file, { charts: true, xlsxImages: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.slice(2).map(b => b.text), ["image_001.png", "차트 1\n분포", "안내", "구분", "항목"])
  assert.deepEqual((await parse(file)).blocks.slice(2).map(b => b.text), ["안내", "구분", "항목"])
})

test("BIFF8 차트 캐시의 참과 거짓, 오류, 문자열을 계열과 행에 맞춰 읽는다", async () => {
  const file = makeXls([{ name: "표", dt: 2, bofType: 0x20, records: [
    rec(0x1003, words(3, 1, 3, 3, 1, 0)), rec(0x1045, words(0)), rec(0x1065, words(1)),
    rec(0x205, words(0, 0, 0, 1)), rec(0x205, words(1, 0, 0, 0x12a)), label(2, 0, "$<u>"),
    rec(0x1065, words(2)), rec(0x205, words(0, 0, 0, 0)), label(1, 0, "제외"), label(2, 0, "기호"),
  ] }])
  const r = await parse(file, { charts: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.slice(1).map(b => b.text), ["차트 1\n계열 1\nFALSE · TRUE\n제외 · #N/A\n기호 · \\$\\<u>"])
})

test("BIFF8 독립 차트와 내장 차트의 글상자를 자기 차트 뒤에 한 번만 읽는다", async () => {
  const shape = (id: number, s: string, flags = 0x212) => [
    rec(0xec, art(0, 0xf011)), obj(30, id), rec(0xec, art(0, 0xf00d)), ...txo(s, flags),
  ]
  const title = (s: string) => rec(0x100d, Buffer.concat([Buffer.of(0, 0, s.length, 1), Buffer.from(s, "utf16le")]))
  const chartBof = rec(0x0809, words(0x600, 0x20, 0, 0, 0, 0, 0, 0))
  const chartEnd = rec(0x000a)
  const file = makeXls([
    { name: "차트", dt: 2, bofType: 0x20, records: [
      ...shape(1, "단위 <u>"), ...shape(2, "출처 $"), ...shape(3, "비공개", 0x8212),
      obj(25, 4), ...txo("주석"), title("연간"),
    ] },
    { name: "본문", records: [
      number(0, 0, 7), ...shape(1, "앞"), obj(5, 2), chartBof, ...shape(1, "근거"),
      chartBof, ...shape(2, "중첩"), chartEnd, title("월별"), chartEnd,
      obj(5, 3), chartBof, ...shape(1, "기간"), title("분기별"), chartEnd, ...shape(4, "뒤"),
    ] },
  ])
  const r = await parse(file, { charts: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.filter(b => b.type === "paragraph").map(b => [b.pageNumber, b.text]), [
    [1, "차트 1\n연간"], [1, "단위 \\<u>"], [1, "출처 \\$"],
    [2, "앞"], [2, "차트 1\n월별"], [2, "근거"], [2, "차트 2\n분기별"], [2, "기간"], [2, "뒤"],
  ])
  for (const opts of [{}, { charts: true, layoutTables: "keep" as const }]) {
    const off = await parse(file, opts)
    assert.ok(off.success, off.error)
    assert.deepEqual(off.blocks.filter(b => b.type === "paragraph").map(b => b.text), ["앞", "뒤"])
  }
})

test("XLSX 도형이 지원하지 않는 이름공간을 요구하면 대체 차트만 읽는다", async () => {
  const file = await xlsx(`<mc:AlternateContent xmlns:e="urn:unsupported">
    <mc:Choice Requires="a e">${pic}${frame("c")}</mc:Choice>
    <mc:Fallback>${frame("f")}</mc:Fallback>
  </mc:AlternateContent>`)
  const r = await parse(file, { charts: true, xlsxImages: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.slice(2).map(b => b.type), ["table"])
  assert.match(r.markdown, /대체 차트/)
  assert.doesNotMatch(r.markdown, /판매량/)
  assert.equal(r.images, undefined)
})

test("XLSX 도형의 여러 선택지 중 요구한 이름공간을 모두 지원하는 첫 분기만 읽는다", async () => {
  const file = await xlsx(`<mc:AlternateContent xmlns:s="http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing">
    <mc:Choice Requires="xdr" xmlns:xdr="urn:unknown">${text("건너뜀")}</mc:Choice>
    <mc:Choice Requires="s a r">${pic}</mc:Choice>
    <mc:Choice Requires="xdr">${text("다음")}</mc:Choice>
    <mc:Fallback>${frame("f")}</mc:Fallback>
  </mc:AlternateContent>`)
  const r = await parse(file, { charts: true, xlsxImages: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.slice(2).map(b => b.text), ["image_001.png"])
  assert.deepEqual(r.images?.map(i => Buffer.from(i.data)), [png])
})
