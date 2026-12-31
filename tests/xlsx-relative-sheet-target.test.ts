import { describe, it } from "node:test"
import assert from "node:assert/strict"
import JSZip from "jszip"
import { parse } from "../src/index.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"
import { REL, RELS } from "./review63k-ooxml-fixtures.js"

async function makeSheetTargetXlsx(sheetTarget: string, link?: string): Promise<ArrayBuffer> {
  const zip = new JSZip()
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>`)
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`)
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>`)
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${sheetTarget}"/>
</Relationships>`)
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>매출보고서</t></is></c></row>
  </sheetData>${link ? `<hyperlinks xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><hyperlink ref="A1" r:id="rId1"/></hyperlinks>` : ""}
</worksheet>`)
  if (link) zip.file("xl/worksheets/_rels/sheet1.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${link}" TargetMode="External"/>
</Relationships>`)
  return await zip.generateAsync({ type: "arraybuffer" })
}

describe("XLSX worksheet relative Target normalization (#464)", () => {
  it("normalizes ./ and ../ relative worksheet targets", async () => {
    for (const target of ["./worksheets/sheet1.xml", "../xl/worksheets/sheet1.xml", "/xl/worksheets/sheet1.xml"]) {
      const res = await parse(await makeSheetTargetXlsx(target))
      assert.match(res.markdown, /매출보고서/, target)
      assert.equal(res.warnings?.length ?? 0, 0, target)
    }
  })

  // 시트는 openOoxml 이 연결한 이름으로 전에도 찾았고, 그 시트의 관계(링크·메모·도형)가 경고 없이 빠졌다
  it("keeps the links of a sheet reached through ./ or ../", async () => {
    for (const target of ["./worksheets/sheet1.xml", "../xl/worksheets/sheet1.xml", "worksheets/sheet1.xml"]) {
      const res = await parse(await makeSheetTargetXlsx(target, "https://example.com/report"))
      assert.match(res.markdown, /\[매출보고서\]\(https:\/\/example\.com\/report\)/, target)
    }
  })

  it("retains legacy compatibility when Target redundantly starts with xl/", async () => {
    const res = await parse(await makeSheetTargetXlsx("xl/worksheets/sheet1.xml"))
    assert.match(res.markdown, /매출보고서/)
    assert.equal(res.warnings?.length ?? 0, 0)
  })

  it("시트 관계 대상과 ZIP 파일의 대소문자가 달라도 칸 링크를 읽는다", async () => {
    const res = await parse(await makeSheetTargetXlsx("worksheets/Sheet1.xml", "https://example.com/report"))
    assert.ok(res.success)
    assert.equal(res.blocks[1].table?.cells[0][0].text, "[매출보고서](https://example.com/report)")
  })
})

describe("XLSX 시트 관계 누락", () => {
  const sheets = [
    { name: "현재", rows: `<row>${inlineCell("A1", "자료1")}</row>` },
    { name: "이전", rows: `<row>${inlineCell("A1", "자료2")}</row>` },
  ]

  for (const [target, value] of [["./worksheets/Sheet1.xml", "자료1"], ["worksheets/sheet2.xml", "자료2"]]) {
    it(`둘째 탭만 ${target}을 가리키면 첫 탭은 선택 범위와 무관하게 건너뛴다`, async () => {
      const bytes = await makeXlsx(sheets, { files: {
        "xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${target}"/></Relationships>`,
      } })
      for (const pages of [1, 2, undefined]) {
        const res = await parse(bytes, { pages })
        assert.ok(res.success)
        assert.equal(res.metadata?.pageCount, 2)
        assert.deepEqual(res.blocks.map(b => [b.pageNumber, b.text ?? b.table?.cells[0][0].text]),
          pages === 1 ? [] : [[2, "이전"], [2, value]])
        assert.deepEqual((res.warnings ?? []).map(w => [w.page, w.code]), pages === 2 ? [] : [[1, "PARTIAL_PARSE"]])
      }
    })
  }

  it("관계 파일이 없을 때 순서대로 적힌 시트만 파일 번호로 찾는다", async () => {
    const zip = await JSZip.loadAsync(await makeXlsx(sheets))
    zip.remove("xl/_rels/workbook.xml.rels")
    const ordered = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 2 })
    assert.ok(ordered.success)
    assert.equal(ordered.blocks[1].table?.cells[0][0].text, "자료2")
    assert.deepEqual(ordered.warnings ?? [], [])

    zip.file("xl/workbook.xml", `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>
      <sheet name="이전" sheetId="2" r:id="rId2"/><sheet name="현재" sheetId="1" r:id="rId1"/></sheets></workbook>`)
    const reordered = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 1 })
    assert.ok(reordered.success)
    assert.deepEqual(reordered.blocks, [])
    assert.deepEqual(reordered.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
  })
})

describe("XLSX 하위 폴더의 통합 문서", () => {
  const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`
  const sheet = (cells: string) => `<worksheet xmlns="${main}"><sheetData><row r="1">${cells}</row></sheetData></worksheet>`
  const nested = (target: string, extra = "") => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
    zip.file("_rels/.rels", RELS(rel("book", "officeDocument", "xl/book/workbook.xml")))
    zip.file("xl/book/workbook.xml", `<workbook xmlns="${main}" xmlns:r="${REL}"><sheets>
      <sheet name="매입" sheetId="1" r:id="rId1"/><sheet name="매출" sheetId="2" r:id="rId2"/></sheets></workbook>`)
    zip.file("xl/book/_rels/workbook.xml.rels", RELS(rel("rId1", "worksheet", target)
      + rel("rId2", "worksheet", "/xl/worksheets/sheet1.xml") + extra))
    zip.file("xl/book/worksheets/sheet1.xml", sheet(inlineCell("A1", "매입 자료")))
    zip.file("xl/worksheets/sheet1.xml", sheet(inlineCell("A1", "매출 자료")))
    return zip
  }

  it("같은 이름의 두 시트를 절대·상대 경로와 선택 범위에 관계없이 구분한다", async () => {
    for (const target of ["/xl/book/worksheets/sheet1.xml", "worksheets/sheet1.xml", "./worksheets/Sheet1.xml"]) {
      const bytes = await nested(target).generateAsync({ type: "nodebuffer" })
      for (const pages of [1, undefined]) {
        const r = await parse(bytes, { pages })
        assert.ok(r.success)
        assert.deepEqual(r.blocks.map(b => b.text ?? b.table?.cells[0][0].text),
          pages === 1 ? ["매입", "매입 자료"] : ["매입", "매입 자료", "매출", "매출 자료"], target)
        assert.deepEqual(r.warnings ?? [], [])
      }
    }
  })

  it("관계가 가리키는 시트가 없으면 상위 폴더의 동명 시트로 대체하지 않는다", async () => {
    const zip = nested("worksheets/sheet1.xml")
    zip.remove("xl/book/worksheets/sheet1.xml")
    const r = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 1 })
    assert.ok(r.success)
    assert.deepEqual(r.blocks, [])
    assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
    assert.match(r.warnings![0].message, /xl\/book\/worksheets\/sheet1.xml/)
  })

  it("통합 문서와 함께 옮긴 공유 문자열과 날짜 서식을 읽는다", async () => {
    const zip = nested("/xl/book/worksheets/sheet1.xml", rel("s", "sharedStrings", "sharedStrings.xml") + rel("f", "styles", "styles.xml"))
    zip.file("xl/book/sharedStrings.xml", `<sst xmlns="${main}"><si><t>올해 실적</t></si></sst>`)
    zip.file("xl/book/styles.xml", `<styleSheet xmlns="${main}"><cellXfs><xf numFmtId="14"/></cellXfs></styleSheet>`)
    zip.file("xl/worksheets/sheet1.xml", sheet('<c r="A1" t="s"><v>0</v></c><c r="B1" s="0"><v>45292</v></c>'))
    const r = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 2 })
    assert.ok(r.success)
    assert.deepEqual(r.blocks[1].table?.cells[0].map(c => c.text), ["올해 실적", "2024-01-01"])
    assert.deepEqual(r.warnings ?? [], [])
  })

  for (const stale of [false, true]) {
    it(`통합 문서의 관계 파일이 없으면 ${stale ? "상위 폴더의 관계 파일" : "시트 번호"}로 시트를 추정하지 않는다`, async () => {
      const zip = nested("worksheets/sheet1.xml")
      zip.remove("xl/book/_rels/workbook.xml.rels")
      if (stale) zip.file("xl/_rels/workbook.xml.rels", RELS(rel("rId1", "worksheet", "/xl/worksheets/sheet1.xml")))
      const r = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 1 })
      assert.ok(r.success)
      assert.deepEqual(r.blocks, [])
      assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
    })
  }

  for (const prefix of ["", "/xl/"]) {
    it(`상위 폴더의 공유 문자열과 서식을 ${prefix ? "직접 가리킬 때만 읽는다" : "누락된 파트 대신 읽지 않는다"}`, async () => {
      const zip = nested("worksheets/sheet1.xml", rel("s", "sharedStrings", prefix + "sharedStrings.xml") + rel("f", "styles", prefix + "styles.xml"))
      zip.file("xl/sharedStrings.xml", `<sst xmlns="${main}"><si><t>이전 자료</t></si></sst>`)
      zip.file("xl/styles.xml", `<styleSheet xmlns="${main}"><cellXfs><xf numFmtId="14"/></cellXfs></styleSheet>`)
      zip.file("xl/book/worksheets/sheet1.xml", sheet('<c r="A1" t="s"><v>0</v></c><c r="B1" s="0"><v>45292</v></c>'))
      const r = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 1 })
      assert.ok(r.success)
      assert.deepEqual(r.blocks[1].table?.cells[0].map(c => c.text), prefix ? ["이전 자료", "2024-01-01"] : ["45292"])
      assert.deepEqual((r.warnings ?? []).map(w => [w.page, w.code]), prefix ? []
        : [[undefined, "PARTIAL_PARSE"], [undefined, "PARTIAL_PARSE"], [1, "PARTIAL_PARSE"]])
    })
  }

  it("스레드 댓글의 작성자도 통합 문서의 폴더에서 찾는다", async () => {
    const zip = nested("/xl/book/worksheets/sheet1.xml", rel("p", "person", "persons/person.xml"))
    zip.file("xl/worksheets/_rels/sheet1.xml.rels", RELS(rel("t", "threadedComment", "../comment.xml")))
    zip.file("xl/comment.xml", '<ThreadedComments><threadedComment ref="A1" personId="p" id="c"><text>확인</text></threadedComment></ThreadedComments>')
    zip.file("xl/persons/person.xml", '<personList><person displayName="이전" id="p"/></personList>')
    zip.file("xl/book/persons/person.xml", '<personList><person displayName="현재" id="p"/></personList>')
    const r = await parse(await zip.generateAsync({ type: "nodebuffer" }), { pages: 2 })
    assert.ok(r.success)
    assert.equal(r.memos?.[0].author, "현재")
  })
})

it("XLSX 시트명의 이스케이프와 직접 쓴 _x0041_을 칸 글처럼 한 번만 푼다", async () => {
  const names = ["예산_x0041_", "예산_x005F_x0041_", "예산_x12"]
  const r = await parse(await makeXlsx(names.map(name => ({ name, rows: `<row>${inlineCell("A1", name)}</row>` }))))
  assert.ok(r.success)
  assert.deepEqual(r.blocks.map(b => b.text ?? b.table?.cells[0][0].text),
    ["예산A", "예산A", "예산_x0041_", "예산_x0041_", "예산_x12", "예산_x12"])
})

it("XLSX 시트명과 칸 글에서 짝 없는 서로게이트는 원래 표기를 유지한다", async () => {
  const cases = [
    ["_xD800_", "_xD800_"],
    ["_xdc00_", "_xdc00_"],
    ["_xD83C__xDF4E_", "🍎"],
    ["_x005F_xD83C__xDF4E_", "_xD83C__xDF4E_"],
    ["_xD800__x0001__xDC00_", "_xD800__xDC00_"],
  ]
  const r = await parse(await makeXlsx(cases.map(([name]) => ({ name, rows: `<row>${inlineCell("A1", name)}</row>` }))))
  assert.ok(r.success)
  assert.deepEqual(r.blocks.map(b => b.text ?? b.table?.cells[0][0].text), cases.flatMap(([, text]) => [text, text]))
  assert.doesNotMatch(r.markdown, /[\uD800-\uDFFF]/u)
})
