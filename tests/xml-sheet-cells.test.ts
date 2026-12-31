import { it } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { makeXlsx } from "./review46-ooxml.js"

const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const ss = "urn:schemas-microsoft-com:office:spreadsheet"
const xml = (body: string) => Buffer.from(`<Workbook xmlns="${ss}" xmlns:ss="${ss}">${body}</Workbook>`)

it("XLSX 원본 칸은 시트 선택과 숨김, 병합, 마지막 좌표 및 실제 숫자 서식을 보존한다", async () => {
  const input = await makeXlsx([
    { name: "제외", rows: `<row><c><v>999</v></c></row>` },
    { name: "선택", state: "hidden", rows: `
      <row r="5" hidden="1">
        <c r="C5" s="1"><v>1.2500</v></c><c s="2"><f>SUM(A1:B2)</f><v>0</v></c>
        <c t="b"><v>0</v></c><c t="e"><f>1/0</f><v>#DIV/0!</v></c>
        <c t="d"><v>2026-01-02</v></c><c s="3"/><c s="4"><v>9007199254740993</v></c>
      </row><row r="1048576"><c r="XFD1048576" s="9"><v>18</v></c></row>`,
      tail: `<mergeCells><mergeCell ref="C5:D5"/></mergeCells>` },
  ], { files: { "xl/styles.xml": `<styleSheet xmlns="${ns}">
    <numFmts><numFmt numFmtId="184" formatCode="#,##0.00"/></numFmts>
    <cellXfs><xf/><xf numFmtId="184"/><xf numFmtId="14"/><xf numFmtId="0"/><xf numFmtId="12oops"/></cellXfs>
  </styleSheet>` } })
  const plain = await parse(input, { pages: 2 })
  const result = await parse(input, { pages: 2, sheetCells: true })
  assert.ok(result.success)
  const { sheetCells, ...rest } = result
  assert.deepEqual(rest, plain)
  assert.deepEqual(sheetCells, [
    { pageNumber: 2, row: 4, col: 2, type: "number", raw: 1.25, literal: "1.2500", numberFormat: { id: 184, code: "#,##0.00" } },
    { pageNumber: 2, row: 4, col: 3, type: "number", raw: 0, formula: "SUM(A1:B2)", numberFormat: { id: 14 } },
    { pageNumber: 2, row: 4, col: 4, type: "boolean", raw: false },
    { pageNumber: 2, row: 4, col: 5, type: "error", raw: "#DIV/0!", formula: "1/0" },
    { pageNumber: 2, row: 4, col: 6, type: "date", raw: "2026-01-02" },
    { pageNumber: 2, row: 4, col: 8, type: "number", raw: 9007199254740992, literal: "9007199254740993" },
    { pageNumber: 2, row: 1048575, col: 16383, type: "number", raw: 18 },
  ])
})

it("XLSX 공유·배열 수식은 빈 글, 결과 없음, 원본 범위를 구별한다", async () => {
  const input = await makeXlsx([{ name: "수식", rows: `<row>
    <c t="str"><f t="shared" si="3" ref="A1:B1">IF(C1&lt;2,"",C1)</f><v/></c>
    <c t="str"><f t="shared" si="3"/></c>
    <c><f t="array" ref="C1:C2">ROW(A1:A2)</f><v/></c>
    <c><f t="shared" si="-1" ref="D1:XFE2"/><v>2</v></c>
    <c t="str"><f> "  $1  " </f><v>  $1  </v></c>
    <c t="s"><v>70</v></c><c/><c><v/></c>
  </row>` }])
  const result = await parse(input, { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells, [
    { pageNumber: 1, row: 0, col: 0, type: "string", raw: "", formula: 'IF(C1<2,"",C1)', formulaInfo: { kind: "shared", index: 3, ref: "A1:B1" } },
    { pageNumber: 1, row: 0, col: 1, type: "uncached", raw: null, formula: 'IF(D1<2,"",D1)', formulaInfo: { kind: "shared", index: 3 } },
    { pageNumber: 1, row: 0, col: 2, type: "uncached", raw: null, formula: "ROW(A1:A2)", formulaInfo: { kind: "array", ref: "C1:C2" } },
    { pageNumber: 1, row: 0, col: 3, type: "number", raw: 2, formula: true, formulaInfo: { kind: "shared" } },
    { pageNumber: 1, row: 0, col: 4, type: "string", raw: "  $1  ", formula: ' "  $1  " ' },
  ])
})

it("XLSX 공유·인라인·수식 글은 제어 문자와 원문을 보존하고 표시용 첨자와 후리가나는 뺀다", async () => {
  for (const comment of ["", "<!-- 주석 -->"]) {
    const rich = `<r><t> $&lt;sub&gt;_x000D_</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>2</t></r>
      <rPh><t>발음</t></rPh><r><t>_x005F_x0001_</t></r>`
    const input = await makeXlsx([{ name: "문자", rows: `<row>
      <c t="s"><v>0</v></c><c t="inlineStr"><is>${rich}</is></c>
      <c t="s"><v>1</v></c><c t="str"><f>CHAR(1)</f><v>_x0001_</v></c>
      <c t="inlineStr"><is><t>_x0002_</t></is></c>
    </row>` }], { sharedStrings: `<sst xmlns="${ns}">${comment}<si>${rich}</si><si><t>_x0001_</t></si></sst>` })
    const result = await parse(input, { sheetCells: true })
    assert.ok(result.success)
    const raw = " $<sub>\r2_x0001_"
    assert.deepEqual(result.sheetCells?.map(c => c.raw), [raw, raw, "\x01", "\x01", "\x02"])
    assert.equal(result.sheetCells?.[3].formula, "CHAR(1)")
    assert.doesNotMatch(result.markdown, /[\x01\x02]/)
    const plain = await parse(input)
    assert.ok(plain.success)
    assert.equal(result.markdown, plain.markdown)
  }
})

it("XML Spreadsheet 2003의 원본 칸은 표 시작점, 병합과 수식의 R1C1 참조를 보존한다", async () => {
  const input = xml(`<Styles><Style ss:ID="n"><NumberFormat ss:Format="0.00"/></Style></Styles>
    <Worksheet ss:Name="제외"><Table><Row><Cell><Data>제외</Data></Cell></Row></Table></Worksheet>
    <Worksheet ss:Name="목록"><Table ss:TopCell="3" ss:LeftCell="2"><Row>
      <Cell ss:StyleID="n" ss:MergeDown="1" ss:Formula="=RC[1]*2"><Data ss:Type="Number">2.00</Data></Cell>
      <Cell><Data ss:Type="Boolean">0</Data></Cell>
      <Cell><Data ss:Type="DateTime">2026-01-01T00:00:00.000</Data></Cell>
      <Cell><Data ss:Type="Error">#N/A</Data></Cell>
    </Row><Row><Cell ss:Formula="=&quot;&quot;"><Data ss:Type="String"/></Cell>
      <Cell ss:Formula="=SUM(R1C1:R2C2)"/><Cell/><Cell><Data> $1 &amp; &lt;sub&gt; </Data></Cell>
    </Row></Table></Worksheet>`)
  const result = await parse(input, { pages: 2, sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells, [
    { pageNumber: 2, row: 2, col: 1, type: "number", raw: 2, literal: "2.00", formula: "RC[1]*2", numberFormat: { code: "0.00" } },
    { pageNumber: 2, row: 2, col: 2, type: "boolean", raw: false },
    { pageNumber: 2, row: 2, col: 3, type: "date", raw: "2026-01-01T00:00:00.000" },
    { pageNumber: 2, row: 2, col: 4, type: "error", raw: "#N/A" },
    { pageNumber: 2, row: 3, col: 2, type: "string", raw: "", formula: '""' },
    { pageNumber: 2, row: 3, col: 3, type: "uncached", raw: null, formula: "SUM(R1C1:R2C2)" },
    { pageNumber: 2, row: 3, col: 5, type: "string", raw: " $1 & <sub> " },
  ])
})

it("XML Spreadsheet 2003에서 수식만 있는 문서는 원본을 요청하면 읽힌다", async () => {
  const input = xml(`<Worksheet ss:Name="수식"><Table><Row><Cell ss:Formula="=1+2"/></Row></Table></Worksheet>`)
  assert.equal((await parse(input)).success, false)
  const result = await parse(input, { sheetCells: true })
  assert.ok(result.success)
  assert.deepEqual(result.sheetCells, [{ pageNumber: 1, row: 0, col: 0, type: "uncached", raw: null, formula: "1+2" }])
})

it("XLSX 기본 숫자 서식과 서식을 끈 칸은 표시 옵션과 무관하게 같은 원본을 낸다", async () => {
  const input = await makeXlsx([{ name: "기본", rows: `<row>
    <c><v>12</v></c><c s="0"><v>12</v></c><c s="1"><v>12</v></c>
  </row>` }], { files: { "xl/styles.xml": `<styleSheet xmlns="${ns}"><cellXfs>
    <xf numFmtId="2"/><xf numFmtId="2" applyNumberFormat="0"/>
  </cellXfs></styleSheet>` } })
  const result = await parse(input, { sheetCells: true, xlsxFormat: true })
  const plain = await parse(input, { sheetCells: true })
  assert.ok(result.success && plain.success)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["12.00", "12.00", "12"])
  assert.deepEqual(plain.blocks[1].table?.cells[0].map(c => c.text), ["12", "12", "12"])
  assert.deepEqual(result.sheetCells, plain.sheetCells)
  assert.deepEqual(result.sheetCells?.map(c => c.numberFormat), [{ id: 2 }, { id: 2 }, undefined])
})

it("XML 시트의 미계산 수식은 원본을 요청했을 때 다른 빈 시트의 선택도 허용한다", async () => {
  const file = xml('<Worksheet ss:Name="A"><Table><Row><Cell ss:Formula="=1+2"/></Row></Table></Worksheet><Worksheet ss:Name="B"/>')
  assert.equal((await parse(file, { pages: 2 })).success, false)
  const r = await parse(file, { pages: 2, sheetCells: true })
  assert.ok(r.success, r.error)
  assert.equal(r.markdown, "## B")
  assert.deepEqual(r.sheetCells, [])
})
