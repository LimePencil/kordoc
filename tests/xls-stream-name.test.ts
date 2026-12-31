import { describe, it } from "node:test"
import assert from "node:assert/strict"
import CFB from "cfb"
import { detectOle2Format, parse, parseXls } from "../src/index.js"
import { inspectOle2Format } from "../src/detect.js"
import { oleChartXml, oleObjectBlocks, workbookStorageBlocks } from "../src/hwp5/ole-chart.js"
import { MAX_TABLE_CELLS } from "../src/table/builder.js"
import type { ParseWarning } from "../src/types.js"
import { label, makeXls, mergeCells } from "./review51-xls.js"

function workbook(text: string): Buffer {
  const xls = makeXls([{ name: "자료", records: [label(0, 0, text)] }])
  const cfb = CFB.read(Buffer.from(xls), { type: "buffer" })
  return Buffer.from(cfb.FileIndex.find(e => e.name === "Workbook")!.content)
}

function ole2(streams: Record<string, Buffer>): ArrayBuffer {
  const cfb = CFB.utils.cfb_new()
  for (const [path, data] of Object.entries(streams)) CFB.utils.cfb_add(cfb, "/" + path, data)
  return new Uint8Array(CFB.write(cfb, { type: "buffer" }) as Buffer).buffer
}

function disconnectRoot(bytes: Buffer): void {
  const rootOffset = (bytes.readUInt32LE(48) + 1) * (1 << bytes.readUInt16LE(30))
  bytes.writeUInt32LE(0xffffffff, rootOffset + 76)
}

describe("XLS 통합 문서 스트림 이름", () => {
  const data = workbook("예산액")
  for (const name of ["WORKBOOK", "workbook", "WorkBook", "BOOK", "book", "bOoK"]) {
    it(`${name} 으로 형식을 판별하고 칸을 읽는다`, async () => {
      const file = ole2({ [name]: data })
      assert.equal(detectOle2Format(file), "xls")
      const result = await parse(file)
      assert.ok(result.success)
      assert.equal(result.fileType, "xls")
      assert.match(result.markdown, /예산액/)
    })
  }

  it("Book 이 함께 있어도 Workbook 을 먼저 읽는다", async () => {
    const result = await parseXls(ole2({ Book: workbook("이전 값"), WORKBOOK: data }))
    assert.ok(result.success)
    assert.match(result.markdown, /예산액/)
    assert.doesNotMatch(result.markdown, /이전 값/)
  })

  it("하위 저장소가 없으면 루트의 자식 연결이 끊겨도 유일한 스트림을 읽는다", async () => {
    const file = ole2({ Workbook: data })
    disconnectRoot(Buffer.from(file))
    const result = await parse(file)
    assert.ok(result.success)
    assert.match(result.markdown, /예산액/)
  })

  it("삽입 개체의 스트림과 비슷한 이름은 통합 문서로 보지 않는다", async () => {
    const file = ole2({ WordDocument: Buffer.from("doc"), "ObjectPool/Workbook": data, Workbook1: data })
    assert.equal(inspectOle2Format(file), "doc")
    assert.equal((await parseXls(file)).success, false)
  })
})

describe("삽입된 XLS 통합 문서", () => {
  const merged = Buffer.from(makeXls([{ name: "내역", records: [label(0, 0, "예산"), ...mergeCells([[0, 0, 0, 1]])] }]))

  it("대소문자가 다른 통합 문서 스트림도 시트 표로 읽는다", () => {
    const data = workbook("예산액")
    for (const name of ["WORKBOOK", "bOoK"]) {
      const blocks = workbookStorageBlocks(Buffer.from(ole2({ [name]: data })))
      assert.equal(blocks[0]?.table?.cells[0][0].text, "예산액")
    }
  })

  it("하위 저장소에만 통합 문서가 있는 개체는 경고 없이 건너뛴다", () => {
    const file = ole2({ WordDocument: Buffer.from("doc"), "ObjectPool/Workbook": workbook("예산액") })
    const warnings: ParseWarning[] = []
    assert.deepEqual(workbookStorageBlocks(Buffer.from(file), warnings), [])
    assert.deepEqual(warnings, [])
  })

  it("하위 개체의 차트 대신 루트의 통합 문서를 읽는다", () => {
    const xml = Buffer.from("<c:chartSpace/>")
    const wrap = (streams: Record<string, Buffer>) => {
      const storage = Buffer.from(ole2(streams)), head = Buffer.alloc(4)
      head.writeUInt32LE(storage.length)
      return Buffer.concat([head, storage])
    }
    const data = wrap({ Workbook: workbook("예산액"), "ObjectPool/OOXMLChartContents": xml })
    assert.equal(oleObjectBlocks(data)[0]?.table?.cells[0][0].text, "예산액")
    assert.equal(oleChartXml(data), null)
    const chart = wrap({ OOXMLChartContents: xml })
    assert.deepEqual(oleChartXml(chart), xml)
    disconnectRoot(chart.subarray(4))
    assert.deepEqual(oleChartXml(chart), xml)
  })

  it("일부 시트를 읽지 못하면 남은 표와 함께 바깥 문서에 경고를 낸다", () => {
    const file = makeXls([
      { name: "내역", records: [label(0, 0, "예산액")] },
      { name: "누락", lbPlyPos: 0xffffffff, records: [] },
    ])
    const warnings: ParseWarning[] = []
    const blocks = workbookStorageBlocks(Buffer.from(file), warnings)
    assert.equal(blocks[0]?.table?.cells[0][0].text, "예산액")
    assert.deepEqual(warnings.map(w => w.code), ["PARTIAL_PARSE"])
    assert.match(warnings[0].message, /^엑셀 개체 .*누락/)
    assert.equal(warnings[0].page, undefined)
  })

  it("원본 병합 좌표가 잘리면 바깥 문서에 시트 번호 없이 알린다", () => {
    const warnings: ParseWarning[] = []
    const blocks = workbookStorageBlocks(merged, warnings, undefined, { left: 100, sourceMergeCount: MAX_TABLE_CELLS })
    assert.equal(blocks[0]?.type, "table")
    assert.equal(blocks[0].table?.sourceMerges, undefined)
    assert.deepEqual(warnings.map(w => w.code), ["TRUNCATED_TABLE"])
    assert.match(warnings[0].message, /^엑셀 개체 .*내역.*원본 병합/)
    assert.equal(warnings[0].page, undefined)
  })

  it("칸 글 문단으로 바꾼 표는 바깥 문서 예산에만 센다", () => {
    const warnings: ParseWarning[] = []
    const budget = { used: MAX_TABLE_CELLS, refused: 0 }
    const blocks = workbookStorageBlocks(merged, warnings, budget)
    assert.equal(blocks[0]?.text, "엑셀 개체: 내역\n예산")
    assert.deepEqual(blocks[0].sourceMerges, [{ r1: 0, r2: 0, c1: 0, c2: 1 }])
    assert.equal(budget.refused, 1)
    assert.deepEqual(warnings, [])
  })
})
