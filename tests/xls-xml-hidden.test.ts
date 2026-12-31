import assert from "node:assert/strict"
import { it } from "node:test"
import { parse } from "../src/index.js"

const ns = "urn:schemas-microsoft-com:office:spreadsheet"
const book = (body: string) => Buffer.from(`<Workbook xmlns="${ns}" xmlns:s="${ns}" xmlns:x="urn:schemas-microsoft-com:office:excel">${body}</Workbook>`)

it("XML 시트의 숨긴 행·열은 빈칸을 뺀 표에서도 원본 주소를 알리고 값과 수식을 보존한다", async () => {
  const body = `<Worksheet s:Name="목록"><Table s:TopCell="5" s:LeftCell="3">
    <Column s:Index="2" s:Span="1" s:Hidden="1"/><Column s:Hidden="0"/>
    <Row s:Index="3" s:Span="2" s:Hidden="1"><Cell><Data>비공개 메모</Data></Cell></Row>
    <Row><Cell><Data>공개</Data></Cell><Cell><Data>원본</Data></Cell>
      <Cell s:Formula="=1000+234"><Data s:Type="Number">1234</Data></Cell><Cell><Data>끝</Data></Cell></Row>
  </Table></Worksheet>`
  for (const options of [{}, { xlsxFormat: true }, { sheetCells: true }]) {
    const result = await parse(book(body), options)
    const plain = await parse(book(body.replaceAll('s:Hidden="1"', 's:Hidden="0"')), options)
    assert.ok(result.success && plain.success)
    assert.equal(result.markdown, plain.markdown)
    assert.deepEqual(result.sheetCells, plain.sheetCells)
    if (options.sheetCells) assert.equal(result.sheetCells?.find(c => c.row === 9 && c.col === 4)?.formula, "1000+234")
    const block = result.blocks[1]
    assert.deepEqual(block.table?.sourceRows, [6, 9])
    assert.deepEqual(block.table?.sourceCols, [2, 3, 4, 5])
    assert.deepEqual(block.invisibleText, [
      { reason: "hidden", cells: "7:7", text: "비공개 메모", chars: 5 },
      { reason: "hidden", cells: "D:E", text: "원본 1234", chars: 6 },
    ])
    assert.deepEqual(result.warnings?.filter(w => w.code === "INVISIBLE_TEXT").map(w => w.page), [1, 1])
    assert.equal(plain.blocks[1].invisibleText, undefined)
    const warning = result.warnings?.find(w => w.sheetIssue === "format")
    assert.equal(warning?.code, "PARTIAL_PARSE")
    assert.doesNotMatch(warning!.message, /숨김|그림/)
  }
})

it("XML 시트의 병합 범위에서 보이는 행과 열이 하나씩 남으면 숨긴 글로 세지 않는다", async () => {
  const result = await parse(book(`<Worksheet s:Name="병합"><Table>
    <Column s:Index="3" s:Hidden="1" s:Span="1"/>
    <Row s:Hidden="1" s:Span="1"><Cell s:MergeDown="3"><Data>모두 숨김</Data></Cell>
      <Cell s:MergeDown="4"><Data>끝 행 공개</Data></Cell></Row>
    <Row s:Hidden="1" s:Span="1"/>
    <Row><Cell s:Index="3" s:MergeAcross="1"><Data>숨긴 두 열</Data></Cell></Row>
    <Row><Cell s:Index="3" s:MergeAcross="2"><Data>끝 열 공개</Data></Cell></Row>
  </Table></Worksheet>`))
  assert.ok(result.success)
  assert.deepEqual(result.blocks[1].invisibleText?.map(m => [m.cells, m.text]), [["1:1", "모두 숨김"], ["C:C", "숨긴 두 열"]])
  assert.deepEqual(result.blocks[1].table?.sourceMerges?.map(m => [m.r2, m.c2]), [[3, 0], [4, 1], [4, 3], [5, 4]])
})

it("XML 시트 선택 밖의 숨긴 글은 내지 않고 숨긴 시트는 한 곳으로 알린다", async () => {
  for (const state of ["SheetHidden", "SheetVeryHidden"]) {
    const input = book(`<Worksheet s:Name="첫째"><Table><Row s:Hidden="1"><Cell><Data>제외할 글</Data></Cell></Row></Table></Worksheet>
      <Worksheet s:Name="둘째"><Table><Column s:Hidden="1"/><Row s:Hidden="1">
        <Cell><Data>확인</Data></Cell><Cell><Data>필요</Data></Cell></Row></Table>
        <x:WorksheetOptions><x:Visible>${state}</x:Visible></x:WorksheetOptions></Worksheet>`)
    const r = await parse(input, { pages: 2, sheetCells: true })
    assert.ok(r.success)
    assert.equal(r.blocks[1].table?.sourceSheetHidden, true)
    assert.deepEqual(r.blocks[1].invisibleText, [{ reason: "hidden", text: "확인 필요", chars: 4 }])
    assert.deepEqual(r.warnings?.filter(w => w.code === "INVISIBLE_TEXT").map(w => w.page), [2])
    assert.doesNotMatch(JSON.stringify(r), /제외할 글/)
  }
})

it("XML 시트의 큰 숨김 범위는 칸을 늘리지 않고 다른 이름공간의 Hidden은 무시한다", async () => {
  const result = await parse(book(`<Worksheet s:Name="경계"><Table>
    <Column x:Hidden="1"/><Column s:Index="16384" s:Hidden="true"/>
    <Row s:Hidden="1" s:Span="1048574"><Cell s:MergeDown="1048574"><Data>내부</Data></Cell></Row>
    <Row x:Hidden="1"><Cell><Data>일반</Data></Cell><Cell s:Index="16384"><Data>끝</Data></Cell></Row>
  </Table></Worksheet>`))
  assert.ok(result.success)
  assert.deepEqual(result.blocks[1].table?.sourceRows, [0, 1048575])
  assert.deepEqual(result.blocks[1].table?.sourceCols, [0, 16383])
  assert.deepEqual(result.blocks[1].invisibleText?.map(m => [m.cells, m.text]), [["1:1", "내부"], ["XFD:XFD", "끝"]])
  assert.deepEqual(result.warnings?.map(w => w.code), ["PARTIAL_PARSE"])
})

it("XML 열 서식 주소가 잘못돼도 기본 읽기는 값을 남기고 다음 열의 위치를 추정하지 않는다", async () => {
  for (const attrs of ['s:Index="미정"', 's:Span="9007199254740991"', 's:Index="0"']) {
    const result = await parse(book(`<Worksheet s:Name="목록"><Table>
      <Column ${attrs} s:Hidden="1"/><Column s:Hidden="1"/>
      <Row><Cell><Data>보관 대상</Data></Cell></Row>
    </Table></Worksheet>`))
    assert.ok(result.success)
    assert.equal(result.blocks[1].table?.cells[0][0].text, "보관 대상")
    assert.equal(result.blocks[1].invisibleText, undefined)
  }
})
