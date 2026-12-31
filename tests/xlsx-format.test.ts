import { test } from "node:test"
import assert from "node:assert/strict"
import { parse, type ParseOptions } from "../src/index.js"
import { makeXlsx } from "./review46-ooxml.js"
import { formats, makeXls, number, rec } from "./review51-xls.js"

async function texts(input: ArrayBuffer | Buffer, options?: ParseOptions) {
  const result = await parse(input, options)
  assert.ok(result.success, result.success ? "" : result.error)
  const table = result.blocks.find(b => b.type === "table")?.table
  assert.ok(table)
  return table.cells[0].map(c => c.text)
}

test("xlsxFormat은 XLSX의 내장 숫자·백분율·한국어 날짜와 저장된 수식 결과에만 서식을 적용한다", async () => {
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <cellXfs><xf numFmtId="0"/><xf numFmtId="4"/><xf numFmtId="10"/><xf numFmtId="31"/><xf numFmtId="5"/></cellXfs>
  </styleSheet>`
  const rows = `<row><c s="1"><v>12345.675</v></c><c s="2"><f>1/4</f><v>0.25</v></c>
    <c s="3"><v>45292</v></c><c s="1" t="str"><v>12345.675</v></c>
    <c s="4"><v>12345</v></c><c s="2"><f>2/3</f></c></row>`
  const input = await makeXlsx([{ name: "시트", rows }], { files: { "xl/styles.xml": styles } })
  const raw = ["12345.675", "0.25", "2024-01-01", "12345.675", "12345", "=2/3"]
  assert.deepEqual(await texts(input), raw)
  assert.deepEqual(await texts(input, { xlsxPercent: true }), ["12345.675", "25.00%", ...raw.slice(2)])
  assert.deepEqual(await texts(input, { xlsxFormat: true }), ["12,345.68", "25.00%", "2024년 01월 01일", "12345.675", "12345", "=2/3"])
})

test("BIFF8 XF·FORMAT의 통화 기호·조건·단위와 날짜를 구역별로 표시한다", async () => {
  const codes = [
    '[$₩-412]#,##0;[Red](₩#,##0);"-"', '[>=1000]#,##0.0,"천원";[<0](0.00);0.##"원"',
    '[$-412]yyyy"년" m"월" d"일" (aaa) AM/PM h:mm', '"$"#,##0.00', '[>=1]yyyy/mm/dd;0.0%',
  ]
  const values = [[1, -1234], [1, 1234], [1, 0], [2, 12345], [2, -0.125], [2, 12.5], [3, 45292.625], [4, 1000], [5, 60], [5, 0.125]]
  const records = values.map(([xf, n], i) => number(0, i, n, xf))
  const input = makeXls([{ name: "시트", records }], formats(codes))
  assert.deepEqual(await texts(input, { xlsxFormat: true }), [
    "(₩1,234)", "₩1,234", "-", "12.3천원", "(0.13)", "12.5원", "2024년 1월 1일 (월) 오후 3:00", "\\$1,000.00", "1900/02/29", "12.5%",
  ])
})

test("XLSX 지수 서식은 내장 11과 48의 지수 간격과 반올림을 구분하고 원본을 보존한다", async () => {
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <numFmts><numFmt numFmtId="164" formatCode="0.000E-00"/></numFmts>
    <cellXfs><xf numFmtId="0"/><xf numFmtId="11"/><xf numFmtId="48"/><xf numFmtId="164"/>
      <xf numFmtId="11" applyNumberFormat="0"/></cellXfs>
  </styleSheet>`
  const rows = `<row><c s="1"><v>1.2340e-8</v></c><c s="2"><v>1.234e-8</v></c>
    <c s="1"><v>9.995</v></c><c s="2"><v>999.95</v></c><c s="1"><v>0</v></c>
    <c s="3"><f>-125</f><v>-125</v></c><c s="4"><v>125</v></c>
    <c s="1" t="str"><v>1.234e-8</v></c><c s="1"><v>1000000000000001</v></c></row>`
  const input = await makeXlsx([{ name: "시트", rows }], { files: { "xl/styles.xml": styles } })
  const raw = ["1.234e-8", "1.234e-8", "9.995", "999.95", "0", "-125", "125", "1.234e-8", "1000000000000001"]
  assert.deepEqual(await texts(input), raw)
  assert.deepEqual(await texts(input, { xlsxPercent: true }), raw)
  const result = await parse(input, { xlsxFormat: true, sheetCells: true })
  assert.ok(result.success, result.error)
  assert.deepEqual(result.sheetCells?.[0], {
    pageNumber: 1, row: 0, col: 0, type: "number", raw: 1.234e-8, literal: "1.2340e-8", numberFormat: { id: 11 },
  })
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text),
    ["1.23E-08", "12.3E-9", "1.00E+01", "1.0E+3", "0.00E+00", "-1.250E02", ...raw.slice(6)])
})

test("BIFF8의 내장·사용자 지수 서식은 구역별 부호와 단위를 살리고 잘못된 꼴은 건너뛴다", async () => {
  const codes = [
    "0.00E+00", '0.0E+0;[Red](0.0##E+0)"원";"-"', "0E-0", "0E00", "0.0E+", "0.0E+0E+0", '0.0"E+00"', '0.0"원"E+00', "0.0e+00",
  ]
  const builtins = [11, 48].map(id => rec(0x00e0, Buffer.concat([Buffer.of(0, 0, id, 0), Buffer.alloc(16)])))
  const values = [
    [1, 125], [2, -250], [2, -251.1], [2, 0], [3, 0.002], [4, 125], [5, 125], [6, 125], [7, 125], [8, 125], [9, 125],
    [codes.length + 1, -125], [codes.length + 2, 12500],
  ]
  const records = values.map(([xf, n], i) => number(0, i, n, xf))
  const input = makeXls([{ name: "시트", records }], [...formats(codes), ...builtins])
  assert.deepEqual(await texts(input), values.map(([, n]) => String(n)))
  assert.deepEqual(await texts(input, { xlsxFormat: true }), [
    "1.25E+02", "(2.5E+2)원", "(2.511E+2)원", "-", "2E-3", "125", "125", "125", "125.0E+00", "125", "125", "-1.25E+02", "12.5E+3",
  ])
})

test("미지원 숫자 서식은 원래 값을 유지하고 1904 기준일은 통합 문서에서 읽는다", async () => {
  const codes = ["0.00E++00", "# ?/?", "[DBNum1]0.00", "General", "0.0.0", "0\"미완성", "yyyy.mm.dd", "000-0000"]
  const values = [125, 1.25, 12, 12, 12.3, 10, 0, 123456]
  const records = values.map((n, i) => number(0, i, n, i + 1))
  const input = makeXls([{ name: "시트", records }], [rec(0x0022, Buffer.from([1, 0])), ...formats(codes)])
  assert.deepEqual(await texts(input, { xlsxFormat: true }), ["125", "1.25", "12", "12", "12.3", "10", "1904.01.01", "012-3456"])
})

test("XML Spreadsheet는 StyleID의 NumberFormat을 숫자와 날짜에만 적용한다", async () => {
  const ns = "urn:schemas-microsoft-com:office:spreadsheet"
  const input = Buffer.from(`<Workbook xmlns="${ns}" xmlns:ss="${ns}"><Styles>
    <Style ss:ID="p"><NumberFormat ss:Format="Percent"/></Style>
    <Style ss:ID="d"><NumberFormat ss:Format="yyyy년 m월 d일 aaaa"/></Style>
    <Style ss:ID="cost"><NumberFormat ss:Format="#,##0.00&quot;원&quot;"/></Style>
    <Style ss:ID="child" ss:Parent="cost"/>
  </Styles><Worksheet ss:Name="시트"><Table><Row ss:StyleID="p">
    <Cell ss:StyleID="child"><Data ss:Type="Number">1234.5</Data></Cell>
    <Cell ss:Formula="=1/4"><Data ss:Type="Number">0.25</Data></Cell>
    <Cell ss:StyleID="d"><Data ss:Type="Number">45292</Data></Cell>
    <Cell ss:StyleID="d"><Data ss:Type="DateTime">2024-01-01T00:00:00.000</Data></Cell>
    <Cell ss:StyleID="cost"><Data ss:Type="String">1234.5</Data></Cell>
    <Cell ss:StyleID="unknown"><Data ss:Type="Number">2</Data></Cell>
  </Row></Table></Worksheet></Workbook>`)
  assert.deepEqual(await texts(input), ["1234.5", "0.25", "45292", "2024-01-01T00:00:00.000", "1234.5", "2"])
  assert.deepEqual(await texts(input, { xlsxFormat: true }), ["1,234.50원", "25.00%", "2024년 1월 1일 월요일", "2024년 1월 1일 월요일", "1234.5", "2"])
})

test("XLSX 사용자 서식은 단위와 리터럴을 보존하고 명시적으로 해제한 서식은 쓰지 않는다", async () => {
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <numFmts>
      <numFmt numFmtId="164" formatCode="[$€-407]#,##0.00"/>
      <numFmt numFmtId="165" formatCode="0.0&quot;% &lt;sub&gt;&quot;"/>
      <numFmt numFmtId="166" formatCode="0.0;[Red](0.0);-"/>
      <numFmt numFmtId="167" formatCode="[$-ko-KR]yyyy-mm-dd AM/PM h:mm"/>
    </numFmts>
    <cellXfs><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166"/>
      <xf numFmtId="167"/><xf numFmtId="164" applyNumberFormat="0"/></cellXfs>
  </styleSheet>`
  const rows = `<row><c s="1"><v>1234</v></c><c s="2"><v>0.25</v></c><c s="3"><v>0</v></c>
    <c s="4"><v>45292.625</v></c><c s="5"><v>1234</v></c></row>`
  const input = await makeXlsx([{ name: "시트", rows }], { files: { "xl/styles.xml": styles } })
  assert.deepEqual(await texts(input, { xlsxFormat: true }), ["€1,234.00", "0.3% \\<sub>", "-", "2024-01-01 오후 3:00", "1234"])
})

test("XML의 1904년 기준일과 기본 서식은 숫자에만 사용하고 순환 참조와 잘못된 날짜는 보존한다", async () => {
  const ns = "urn:schemas-microsoft-com:office:spreadsheet"
  const input = Buffer.from(`<Workbook xmlns="${ns}" xmlns:ss="${ns}" xmlns:x="urn:schemas-microsoft-com:office:excel">
    <x:ExcelWorkbook><x:Date1904/></x:ExcelWorkbook><Styles>
      <Style ss:ID="Default"><NumberFormat ss:Format="yyyy.mm.dd"/></Style>
      <Style ss:ID="a" ss:Parent="b"/><Style ss:ID="b" ss:Parent="a"/>
    </Styles><Worksheet ss:Name="시트"><Table><Row>
      <Cell><Data ss:Type="Number">0</Data></Cell>
      <Cell ss:StyleID="a"><Data ss:Type="Number">45292</Data></Cell>
      <Cell><Data ss:Type="DateTime">2024-02-31T00:00:00.000</Data></Cell>
      <Cell><Data ss:Type="Boolean">1</Data></Cell>
    </Row></Table></Worksheet></Workbook>`)
  assert.deepEqual(await texts(input, { xlsxFormat: true }), ["1904.01.01", "45292", "2024-02-31T00:00:00.000", "TRUE"])
})

test("XML 시트 열 서식의 Index·Span과 칸·행 서식 우선순위를 표시와 원본에 같이 적용한다", async () => {
  const ns = "urn:schemas-microsoft-com:office:spreadsheet"
  const files = Buffer.from(`<Workbook xmlns="${ns}" xmlns:ss="${ns}"><Styles>
    <Style ss:ID="p"><NumberFormat ss:Format="Percent"/></Style>
    <Style ss:ID="n"><NumberFormat ss:Format="Fixed"/></Style>
  </Styles><Worksheet ss:Name="값"><Table ss:LeftCell="3"><Column ss:Index="2" ss:Span="1" ss:StyleID="p"/>
    <Column ss:StyleID="n"/><Row>${'<Cell><Data ss:Type="Number">0.25</Data></Cell>'.repeat(4)}</Row>
    <Row ss:StyleID="n"><Cell ss:Index="2"><Data ss:Type="Number">0.5</Data></Cell>
    <Cell ss:StyleID="p"><Data ss:Type="Number">0.5</Data></Cell></Row>
  </Table></Worksheet></Workbook>`)
  const r = await parse(files, { sheetCells: true, xlsxFormat: true })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.sheetCells?.map(c => c.numberFormat?.code), [undefined, "Percent", "Percent", "Fixed", "Fixed", "Percent"])
  assert.deepEqual(r.blocks[1].table?.cells.map(row => row.map(c => c.text)), [["0.25", "25.00%", "25.00%", "0.25"], ["", "0.50", "50.00%", ""]])
})

test("번호 서식은 값이 짧아 묶음이 비면 줄표만 넣지 않는다", async () => {
  const rows = '<row r="1"><c r="A1"><v>1234</v></c><c r="B1"><v>0</v></c><c r="C1"><v>1012345678</v></c></row>'
  const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts><numFmt numFmtId="164" formatCode="0##-####-####"/></numFmts><cellXfs><xf numFmtId="164"/></cellXfs></styleSheet>'
  const input = await makeXlsx([{ name: "번호", rows }], { files: { "xl/styles.xml": styles } })
  assert.deepEqual(await texts(input, { xlsxFormat: true }), ["1234", "0", "010-1234-5678"])
})
