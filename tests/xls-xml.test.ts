import { it } from "node:test"
import assert from "node:assert/strict"
import { detectFormat, parse, parseXls } from "../src/index.js"

const ns = "urn:schemas-microsoft-com:office:spreadsheet"
const bytes = (xml: string) => new TextEncoder().encode(xml).buffer
const workbook = (body: string) => bytes(`<?xml version="1.0"?><Workbook xmlns="${ns}" xmlns:ss="${ns}">${body}</Workbook>`)

it("XML Spreadsheet 2003 — 확장자 없이 시트와 칸 글을 읽고 부분 지원을 알린다", async () => {
  const input = workbook(`<Worksheet ss:Name="수입"><Table><Row><Cell><Data ss:Type="String">합계 &amp; $1 &lt;sub&gt;</Data></Cell></Row></Table></Worksheet>`)
  assert.equal(detectFormat(input), "xls")
  for (const read of [parse, parseXls]) {
    const result = await read(input)
    assert.ok(result.success, result.success ? "" : result.error)
    assert.equal(result.fileType, "xls")
    assert.equal(result.blocks[0].text, "수입")
    assert.equal(result.blocks[1].table?.cells[0][0].text, "합계 & \\$1 \\<sub>")
    assert.ok(result.warnings?.some(w => w.code === "PARTIAL_PARSE"))
  }
})

it("Workbook 루트와 그 이름공간이 모두 일치해야 한다", () => {
  for (const xml of [
    `<Workbook xmlns:ss="${ns}"/>`,
    `<x:Workbook xmlns:x="other" xmlns="${ns}"/>`,
    `<Doc><Workbook xmlns="${ns}"/></Doc>`,
    `<!-- <Workbook xmlns="${ns}"/> --><Doc/>`,
  ]) assert.equal(detectFormat(bytes(xml)), "unknown")
})

it("문자 참조로 쓴 이름공간도 Workbook 루트의 접두사로 판별한다", async () => {
  const encoded = ns.replaceAll(":", "&#58;")
  const input = bytes(`<s:Workbook xmlns:s="${encoded}"><s:Worksheet s:Name="기록"><s:Table>
    <s:Row><s:Cell><s:Data>제목</s:Data></s:Cell></s:Row></s:Table></s:Worksheet></s:Workbook>`)
  assert.equal(detectFormat(input), "xls")
  const result = await parse(input)
  assert.ok(result.success, result.success ? "" : result.error)
  assert.equal(result.blocks[1].table?.cells[0][0].text, "제목")
  assert.equal(detectFormat(bytes(`<Workbook xmlns:s="${encoded}"/>`)), "unknown")
})

it("첫 칸의 U+FEFF 문자 참조 때문에 다음 칸의 글이 앞 칸으로 밀리지 않는다", async () => {
  const input = workbook(`<Worksheet ss:Name="기록"><Table><Row>
    <Cell><Data>&#xFEFF;금액</Data></Cell><Cell><Data>경기 &amp; 강원</Data></Cell>
    <Cell><Data ss:Type="Number">&#49;&#50;&#51;</Data></Cell><Cell><Data>&#xB098;&#xBB34;</Data></Cell>
  </Row></Table></Worksheet>`)
  const result = await parse(input)
  assert.ok(result.success, result.success ? "" : result.error)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["금액", "경기 & 강원", "123", "나무"])
})

it("긴 주석과 처리 명령 뒤에도 실제 Workbook 루트의 이름공간을 확인한다", async () => {
  const prolog = `<?xml version="1.0"?><!--${"note ".repeat(2000)}--><?sheet test?>`
  const xml = `${prolog}<s:Workbook xmlns:s="${ns}"><s:Worksheet s:Name="목록"><s:Table>
    <s:Row><s:Cell><s:Data>값</s:Data></s:Cell></s:Row></s:Table></s:Worksheet></s:Workbook>`
  for (const input of [Buffer.from(xml), Buffer.from("\uFEFF" + xml, "utf16le"), Buffer.from("\uFEFF" + xml, "utf16le").swap16()]) {
    const result = await parse(input)
    assert.ok(result.success, result.success ? "" : result.error)
    assert.equal(result.blocks[1].table?.cells[0][0].text, "값")
  }
  assert.equal(detectFormat(bytes(`${prolog}<Doc><Workbook xmlns="${ns}"/></Doc>`)), "unknown")
  assert.equal(detectFormat(bytes(`<!-- <Workbook xmlns="${ns}"/> ${" ".repeat(5000)}--><Doc/>`)), "unknown")
  assert.equal(detectFormat(bytes(`<Workbook note=">${" ".repeat(5000)}" xmlns="${ns}"/>`)), "xls")
})

it("문서 선언은 건너뛰고 CDATA 안의 DOCTYPE은 칸 글로 남긴다", async () => {
  const input = bytes(`\uFEFF<!DOCTYPE Workbook [<!ENTITY note "내용">]><Workbook xmlns="${ns}" xmlns:ss="${ns}">
    <Worksheet ss:Name="목록"><Table><Row><Cell><Data><![CDATA[<!DOCTYPE html>example]]></Data></Cell>
    <Cell><Data>&lt;!DOCTYPE html&gt;example</Data></Cell></Row></Table></Worksheet></Workbook>`)
  const result = await parse(input)
  assert.ok(result.success, result.success ? "" : result.error)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["<!DOCTYPE html>example", "<!DOCTYPE html>example"])
  assert.deepEqual(result.warnings?.map(w => w.code), ["PARTIAL_PARSE"])
})

it("한 시트에 표가 여러 개면 첫 표만 읽고 그 시트에 경고한다", async () => {
  const input = workbook(`<Worksheet ss:Name="빈 장"><Table/></Worksheet>
    <Worksheet ss:Name="목록"><Table><Row><Cell><Data>첫째</Data></Cell></Row></Table>
      <Table><Row><Cell><Data>둘째</Data></Cell></Row></Table></Worksheet>`)
  const result = await parse(input, { pages: 2 })
  assert.ok(result.success, result.success ? "" : result.error)
  assert.equal(result.blocks[1].table?.cells[0][0].text, "첫째")
  assert.doesNotMatch(result.markdown, /둘째/)
  assert.ok(result.warnings?.some(w => w.code === "PARTIAL_PARSE" && w.page === 2))
  const blank = await parse(input, { pages: 1 })
  assert.ok(blank.success, blank.success ? "" : blank.error)
  assert.equal(blank.markdown.trim(), "## 빈 장")
  assert.ok(!blank.warnings?.some(w => w.page === 2))
})

it("접두사·시트 선택·빈 열·원본 병합 좌표·수식의 저장값", async () => {
  const input = bytes(`<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>
    <s:Workbook xmlns:s="${ns}">
      <s:Worksheet s:Name="제외"/>
      <s:Worksheet s:Name="선택"><s:Table>
        <s:Row s:Index="5">
          <s:Cell s:Index="3" s:MergeAcross="1" s:MergeDown="1"><s:Data s:Type="String"><![CDATA[가 & 나]]></s:Data></s:Cell>
          <s:Cell s:Formula="=1+2"><s:Data s:Type="Number">3</s:Data></s:Cell>
        </s:Row>
        <s:Row><s:Cell s:Index="5"><s:Data s:Type="Boolean">0</s:Data></s:Cell><s:Cell/></s:Row>
      </s:Table></s:Worksheet>
    </s:Workbook>`)
  const result = await parse(input, { pages: 2, keepTrailingEmptyCols: true })
  assert.ok(result.success, result.success ? "" : result.error)
  assert.equal(result.pageCount, 2)
  assert.deepEqual(result.blocks.map(b => b.pageNumber), [2, 2])
  assert.equal(result.blocks[0].text, "선택")
  const table = result.blocks[1].table!
  assert.deepEqual(table.sourceRows, [4, 5])
  assert.deepEqual(table.sourceCols, [0, 1, 2, 3, 4, 5])
  assert.deepEqual(table.sourceMerges, [{ r1: 4, c1: 2, r2: 5, c2: 3 }])
  assert.equal(table.cells[0][2].text, "가 & 나")
  assert.equal(table.cells[0][4].text, "3")
  assert.equal(table.cells[1][4].text, "FALSE")
})

it("표 시작점과 세로 병합을 반영하고 메모의 Data는 칸 값에서 뺀다", async () => {
  const input = workbook(`<Worksheet ss:Name="내역"><Table ss:TopCell="2" ss:LeftCell="3">
    <Row><Cell ss:MergeDown="1"><Data ss:Type="String">품명</Data></Cell></Row>
    <Row><Cell><Comment><Data>메모</Data></Comment><Data ss:Type="String">감자</Data></Cell></Row>
  </Table></Worksheet>`)
  const result = await parse(input)
  assert.ok(result.success, result.success ? "" : result.error)
  assert.deepEqual(result.blocks[1].table?.sourceCols, [2, 3])
  assert.deepEqual(result.blocks[1].table?.sourceRows, [1, 2])
  assert.match(result.markdown, /감자/)
  assert.doesNotMatch(result.markdown, /메모/)
})

it("위치와 병합 속성 앞뒤의 공백은 원본 좌표에 영향을 주지 않는다", async () => {
  const input = workbook(`<Worksheet ss:Name="기록"><Table ss:TopCell=" 5 " ss:LeftCell=" 4 ">
    <Row ss:Index=" 2 "><Cell ss:Index=" 2 " ss:MergeAcross=" 1 " ss:MergeDown=" 1 "><Data>병합</Data></Cell></Row>
    <Row><Cell><Data>처음</Data></Cell><Cell><Data>끝</Data></Cell></Row>
  </Table></Worksheet>`)
  const result = await parse(input)
  assert.ok(result.success, result.success ? "" : result.error)
  const table = result.blocks[1].table!
  assert.deepEqual(table.sourceRows, [5, 6])
  assert.deepEqual(table.sourceCols, [3, 4, 6])
  assert.deepEqual(table.sourceMerges, [{ r1: 5, c1: 4, r2: 6, c2: 5 }])
})

it("Boolean 값은 앞뒤 공백을 빼고 판별하되 문자열 숫자는 그대로 둔다", async () => {
  const input = workbook(`<Worksheet ss:Name="기록"><Table><Row>
    <Cell><Data ss:Type="Boolean"> 0 </Data></Cell><Cell><Data ss:Type="Boolean">&#10;1&#10;</Data></Cell>
    <Cell><Data ss:Type="String">1</Data></Cell>
  </Row></Table></Worksheet>`)
  const result = await parse(input)
  assert.ok(result.success, result.success ? "" : result.error)
  assert.deepEqual(result.blocks[1].table?.cells[0].map(c => c.text), ["FALSE", "TRUE", "1"])
})

it("지원하는 값 없이 끝나거나 칸 위치를 복구할 수 없는 시트는 거절한다", async () => {
  for (const body of [
    '<Cell ss:Formula="=1+2"/>',
    '<Cell><Data xmlns="other">값</Data></Cell>',
    '<Cell ss:Index="99999999"><Data>값</Data></Cell>',
    '<Cell ss:Index="2x"><Data>값</Data></Cell>',
    '<Cell ss:Index="  "><Data>값</Data></Cell>',
    '<Cell ss:Index=" 1 2 "><Data>값</Data></Cell>',
    '<Cell ss:MergeAcross="2"/><Cell ss:Index="2"><Data>겹침</Data></Cell>',
  ]) {
    const result = await parse(workbook(`<Worksheet ss:Name="자료"><Table><Row>${body}</Row></Table></Worksheet>`))
    assert.equal(result.success, false)
    assert.equal(result.fileType, "xls")
  }
})

it("값이 있는 통합 문서에서 빈 시트만 골라도 그 제목과 쪽 번호를 낸다", async () => {
  const xml = new TextDecoder().decode(workbook(`<Worksheet ss:Name="다른 시트"><Table><Row><Cell>
    <Data ss:Type="String">${"가".repeat(4500)}</Data></Cell></Row></Table></Worksheet>
    <Worksheet ss:Name="빈 시트"><Table/></Worksheet>`))
  for (const input of [Buffer.from(xml), Buffer.from("\uFEFF" + xml, "utf16le")]) {
    const progress: number[] = []
    const result = await parse(input, { pages: 2, onProgress: n => progress.push(n) })
    assert.ok(result.success, result.success ? "" : result.error)
    assert.equal(result.pageCount, 2)
    assert.deepEqual(progress, [2])
    assert.deepEqual(result.blocks, [{ type: "heading", text: "빈 시트", level: 2, pageNumber: 2 }])
    assert.equal(result.markdown.trim(), "## 빈 시트")
    assert.deepEqual(result.warnings?.map(w => w.code), ["PARTIAL_PARSE"])
  }
})

it("다른 시트가 있어도 읽지 못한 내용이나 값이 전혀 없는 통합 문서를 빈 시트로 오인하지 않는다", async () => {
  for (const [first, second] of [
    ["<Data>값</Data>", '<Cell ss:Formula="=1+2"/>'],
    ["<Data>값</Data>", '<Cell><Data xmlns="other">값</Data></Cell>'],
    ["<Data>값</Data>", '<Cell ss:Formula="=1+2"><Data ss:Type="String"/></Cell>'],
    ["<Data>값</Data>", '<Cell><Data ss:Type="Number"/></Cell>'],
    ["<Data>값</Data>", '<Cell><Data xmlns="other"/></Cell>'],
    ["<Comment><Data>메모</Data></Comment>", ""],
    ["", ""],
  ]) {
    const input = workbook(`<Worksheet ss:Name="첫째"><Table><Row><Cell>${first}</Cell></Row></Table></Worksheet>
      <Worksheet ss:Name="둘째"><Table><Row>${second}</Row></Table></Worksheet>`)
    assert.equal((await parse(input, { pages: 2 })).success, false)
  }
})

it("빈 시트에서는 칸의 빈 문자열과 시트 직계의 보기 설정·이름·쪽 나눔을 허용한다", async () => {
  const opts = '<x:WorksheetOptions><x:Zoom>100</x:Zoom><x:Selected/></x:WorksheetOptions>'
  for (const [body, success] of [
    [`<Table/>${opts}`, true],
    ['<Names><NamedRange ss:Name="Print_Area" ss:RefersTo="=기록!R1C1:R8C4"/></Names><Table/>', true],
    ['<Table/><x:PageBreaks><x:RowBreaks><x:RowBreak><x:Row>10</x:Row></x:RowBreak></x:RowBreaks></x:PageBreaks>', true],
    ['<Table/><x:Names/>', false],
    ['<Table/><PageBreaks/>', false],
    ['<Names><Cell><Data>값</Data></Cell></Names><Table/>', false],
    ['<Table/><x:PageBreaks><Data xmlns="other">값</Data></x:PageBreaks>', false],
    ['<Table><Row><Cell><Names/></Cell></Row></Table>', false],
    ['<Table><Row><Cell><Data ss:Type="String"></Data></Cell></Row></Table>', true],
    ['<Table><Row><Cell><Data/></Cell></Row></Table>', true],
    ['<Table/><Table><Row><Cell><Data>둘째 표</Data></Cell></Row></Table>', true],
    ['<Table><Row><Data/></Row></Table>', false],
    ['<Table><Row><Cell><Data/><Data/></Cell></Row></Table>', false],
    [`<Table><Row><Cell>${opts}</Cell></Row></Table>`, false],
    ['<Table/><WorksheetOptions xmlns="other"/>', false],
  ] as const) {
    const input = workbook(`<Worksheet ss:Name="기록"><Table><Row><Cell><Data>1</Data></Cell></Row></Table></Worksheet>
      <Worksheet ss:Name="빈 장" xmlns:x="urn:schemas-microsoft-com:office:excel">${body}</Worksheet>`)
    const result = await parse(input, { pages: 2 })
    assert.equal(result.success, success, body)
    if (result.success) assert.equal(result.markdown.trim(), "## 빈 장")
  }
})

const namedRange = '<Names><NamedRange ss:Name="Input" ss:RefersTo="=Blank!R1C1"/></Names>'
const namedCell = '<NamedCell ss:Name="Input"/>'
const withBlank = (body: string) => workbook(
  `<Worksheet ss:Name="값"><Table><Row><Cell><Data>42</Data></Cell></Row></Table></Worksheet>
   <Worksheet ss:Name="Blank" xmlns:x="urn:schemas-microsoft-com:office:excel">${body}</Worksheet>`)

for (const [name, body] of [
  ["이름 정의", `${namedRange}<Table><Row><Cell>${namedCell}</Cell></Row></Table>`],
  ["유효성 검사", '<Table/><x:DataValidation><x:Range>R1C1</x:Range><x:Type>Whole</x:Type><x:Min>1</x:Min><x:Max>10</x:Max></x:DataValidation>'],
  ["자동 필터", '<Table/><x:AutoFilter x:Range="R1C1:R1C2"/>'],
  ["필터 조건", `<Table/><x:AutoFilter x:Range="R1C1:R2C1"><x:AutoFilterColumn x:Index="1">
    <x:AutoFilterCondition x:Operator="Equals" x:Value="값"/></x:AutoFilterColumn></x:AutoFilter>`],
]) {
  it(`${name}만 있는 빈 시트는 따로 골라도 제목과 원래 쪽 번호를 유지한다`, async () => {
    const input = withBlank(body)
    const all = await parse(input)
    const selected = await parse(input, { pages: 2 })
    assert.ok(all.success, all.success ? "" : all.error)
    assert.ok(selected.success, selected.success ? "" : selected.error)
    assert.deepEqual(selected.blocks, all.blocks.filter(b => b.pageNumber === 2))
    assert.equal(selected.markdown.trim(), "## Blank")
  })
}

it("이름이 있는 칸의 값은 읽고 지원하지 않는 내용을 시트 설정으로 넘기지 않는다", async () => {
  const input = withBlank(`${namedRange}<Table><Row><Cell><Data>37</Data>${namedCell}</Cell></Row></Table>`)
  const selected = await parse(input, { pages: 2 })
  assert.ok(selected.success, selected.success ? "" : selected.error)
  assert.equal(selected.blocks[1].table?.cells[0][0].text, "37")
  for (const body of [
    `<Table><Row>${namedCell}</Row></Table>`,
    `<Table><Row><Cell ss:Formula="=1+2">${namedCell}</Cell></Row></Table>`,
    '<Table><Row><Cell><NamedCell ss:Name="Input"><Data/></NamedCell></Cell></Row></Table>',
    '<Table/><AutoFilter x:Range="R1C1:R1C2"/>',
    '<Table/><x:AutoFilter x:Range="R1C1:R1C2"><x:Data>값</x:Data></x:AutoFilter>',
    '<Table/><x:DataValidation><x:Range>R1C1</x:Range>값</x:DataValidation>',
    '<Table/><x:DataValidation><x:Range>R1C1</x:Range><x:Type><Data>값</Data></x:Type></x:DataValidation>',
  ]) assert.equal((await parse(withBlank(body), { pages: 2 })).success, false, body)
})

function koreanWorkbook(encoding: string, padding = "", text = "\xb0\xa1") {
  return Buffer.from(`<?xml version="1.0" ${padding}encoding="${encoding}"?><Workbook xmlns="${ns}" xmlns:ss="${ns}">
    <Worksheet ss:Name="\xb3\xaa"><Table><Row><Cell><Data ss:Type="String">${text}</Data></Cell></Row></Table></Worksheet>
  </Workbook>`, "latin1")
}

it("EUC-KR과 별칭으로 선언된 시트 이름과 칸 글을 읽는다", async () => {
  for (const [encoding, padding] of [["EUC-KR"], ["ks_c_5601-1987"], ["windows-949"], ["CP949"], ["CP949", " ".repeat(5000)]]) {
    const result = await parse(koreanWorkbook(encoding, padding))
    assert.ok(result.success, result.success ? "" : result.error)
    assert.equal(result.blocks[0].text, "나")
    assert.equal(result.blocks[1].table?.cells[0][0].text, "가")
    assert.deepEqual(result.warnings?.map(w => w.code), ["PARTIAL_PARSE"])
  }
})

it("CP949·EUC-KR의 유로와 등록 기호를 문자 참조로 쓴 것과 같이 읽는다", async () => {
  for (const encoding of ["CP949", "EUC-KR"]) {
    const result = await parse(koreanWorkbook(encoding, "", "\xb0\xa1\xa2\xe6\xa2\xe7\x81\x41 &#x20ac;&#xae;"))
    assert.ok(result.success, result.success ? "" : result.error)
    assert.equal(result.blocks[1].table?.cells[0][0].text, "가€®갂 €®")
  }
})

it("CP949 기호 뒤의 잘못된 바이트는 거절한다", async () => {
  const result = await parse(koreanWorkbook("CP949", "", "\xa2\xe6\xff"))
  assert.equal(result.success, false)
  if (!result.success) assert.match(result.error, /인코딩/)
})

it("알 수 없는 인코딩을 UTF-8로 읽어 깨진 글을 내지 않는다", async () => {
  const result = await parse(koreanWorkbook("x-unknown"))
  assert.equal(result.success, false)
  if (!result.success) assert.match(result.error, /인코딩/)
})

it("행 서식 Span 다음 행의 명시적·암시적 위치를 보존하고 값을 반복하지 않는다", async () => {
  for (const index of ["", 'ss:Index="3"']) {
    const result = await parse(workbook(`<Worksheet ss:Name="목록"><Table>
      <Row ss:Span="1" ss:Height="18"/>
      <Row ${index}><Cell><Data ss:Type="String">기록</Data></Cell></Row>
    </Table></Worksheet>`))
    assert.ok(result.success, result.success ? "" : result.error)
    assert.deepEqual(result.blocks[1].table?.sourceRows, [2])
    assert.equal(result.blocks[1].table?.cells[0][0].text, "기록")
  }
  const outside = workbook(`<Worksheet ss:Name="목록"><Table>
    <Row ss:Index="1048576" ss:Span="1"><Cell><Data>끝</Data></Cell></Row>
  </Table></Worksheet>`)
  assert.equal((await parse(outside)).success, false)
})
