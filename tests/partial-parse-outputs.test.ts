import { test } from "node:test"
import assert from "node:assert/strict"
import { writeFileSync } from "node:fs"
import { join } from "node:path"
import { convertFiles } from "../src/cli/convert.js"
import { chunkPage } from "../src/mcp/tools-parse.js"
import { parse } from "../src/parse.js"
import type { ParseResult, ParseSuccess } from "../src/types.js"
import { watchWebhookBody } from "../src/watch.js"
import { call, withRoot } from "./review46-mcp.js"
import { makeXlsx } from "./review46-ooxml.js"

const partialBook = () => makeXlsx([{
  name: "내역",
  rows: '<row r="1"><c r="A1"><v>7</v></c><c r="B1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>',
}])

test("CLI chunks 는 청크 배열과 별도로 부분 읽기 경고를 알린다. --silent 면 생략한다", async () => {
  await withRoot(async root => {
    const path = join(root, "내역.cell")
    writeFileSync(path, await partialBook())
    for (const silent of [false, true]) {
      let stdout = "", stderr = ""
      assert.ok(await convertFiles([path], { format: "chunks", silent }, s => { stdout += s }, undefined, s => { stderr += s }))
      assert.ok(Array.isArray(JSON.parse(stdout)))
      assert.match(stdout, /7/)
      if (silent) assert.equal(stderr, "")
      else assert.match(stderr, /내역\.cell.*칸 2개.*PARTIAL_PARSE/)
    }
  })
})

for (const [tool, args] of [["parse_pages", { pages: "1" }], ["parse_table", { table_index: 0 }]] as const) {
  test(`MCP ${tool} 는 빠진 칸 수를 본문 앞에 알린다`, async () => {
    await withRoot(async root => {
      const file_path = join(root, "부분.cell")
      writeFileSync(file_path, await partialBook())
      const result = await call(tool, { file_path, ...args })
      assert.ok(!result.isError, result.text)
      assert.match(result.text, /칸 2개[\s\S]*7/)
    })
  })
}

test("MCP parse_chunks 는 배열 첫 항목 또는 쪽 응답에 경고를 한 번만 싣는다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "부분.cell")
    const data = await partialBook()
    writeFileSync(file_path, data)
    const result = await parse(data)
    assert.ok(result.success && result.warnings?.some(w => w.code === "PARTIAL_PARSE" && /칸 2개/.test(w.message)))
    const read = async (chunk_offset?: number) => {
      const out = await call("parse_chunks", { file_path, chunk_offset, include_table_cells: true })
      assert.ok(!out.isError, out.text)
      return JSON.parse(out.text)
    }
    const chunks = await read()
    assert.ok(Array.isArray(chunks))
    assert.deepEqual(chunks[0].warnings, result.warnings)
    assert.equal(chunks[1].warnings, undefined)
    assert.equal(chunks[1].table.cells[0][0], "7")
    for (const offset of [0, 1, chunks.length]) {
      const page = await read(offset)
      assert.deepEqual(page.warnings, result.warnings)
      assert.equal(page.offset, offset)
      assert.equal(page.total, chunks.length)
      assert.equal(page.chunks.length, chunks.length - offset)
    }
  })
})

test("MCP 청크가 없거나 응답 상한을 넘겨도 경고를 남기고 빈 청크를 만들지 않는다", () => {
  const warnings = [{ code: "PARTIAL_PARSE", message: "일부 누락" }] as const
  const empty = JSON.parse(chunkPage([], undefined, 2000, [...warnings]))
  assert.deepEqual(empty, { total: 0, offset: 0, chunks: [], warnings })
  const out = chunkPage([{ text: "가".repeat(2500) }, { text: "뒤" }], undefined, 2000, [...warnings])
  assert.ok(out.length <= 2000)
  const page = JSON.parse(out)
  assert.deepEqual(page.warnings, warnings)
  assert.equal(page.next_offset, 1)
  assert.equal(page.chunks[0].text_truncated, true)
})

test("MCP 청크는 부분 읽기 경고만 싣고 경고가 많고 길어도 응답 상한을 지킨다", () => {
  const chunks = [{ text: "본문" }]
  const clean = chunkPage(chunks, undefined, undefined, [{ code: "OCR_APPLIED", message: "인식함" }])
  assert.deepEqual(JSON.parse(clean), chunks)
  const many = Array(100).fill({ code: "PARTIAL_PARSE", message: "가".repeat(5000) })
  const out = chunkPage(chunks, undefined, undefined, many)
  assert.ok(out.length <= 200_000)
  const first = JSON.parse(out)[0]
  assert.equal(first.text, "본문")
  assert.match(first.warnings.at(-1).message, /건 더/)
})

test("watch 알림은 실패한 통합 문서 형식과 부분 읽기 여부를 담고 경고 원문은 싣지 않는다", () => {
  const payload = (result: ParseResult) => JSON.parse(watchWebhookBody("부분.nxl", "chunks", result))
  const failure = payload({ success: false, fileType: "xls", error: "읽기 실패" })
  assert.equal(failure.format, "xls")
  assert.equal(failure.error, "읽기 실패")
  const success: ParseSuccess = { success: true, fileType: "xls", markdown: "내용", blocks: [] }
  assert.equal(payload(success).partial, undefined)
  const partial = payload({ ...success, warnings: Array(1000).fill({ code: "PARTIAL_PARSE", message: "비공개" }) })
  assert.equal(partial.partial, true)
  assert.doesNotMatch(JSON.stringify(partial), /비공개|내용/)
  assert.ok(JSON.stringify(partial).length < 500)
})
