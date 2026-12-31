import { test } from "node:test"
import assert from "node:assert/strict"
import { existsSync, writeFileSync } from "node:fs"
import { join } from "node:path"
import CFB from "cfb"
import { convertFiles } from "../src/cli/convert.js"
import { call, withRoot } from "./review46-mcp.js"
import { parse, parseXls } from "../src/index.js"
import { parseXlsDocumentSync } from "../src/xls/parser.js"
import { readRecords } from "../src/xls/record.js"
import { makeXls, number, rec } from "./review51-xls.js"

function workbook(version: number, sheet = false): ArrayBuffer {
  const file = makeXls([{ name: "표", records: [number(0, 0, 37)] }])
  const doc = CFB.read(Buffer.from(file), { type: "buffer" })
  const entry = CFB.find(doc, "/Workbook")!
  const data = Buffer.from(entry.content)
  const bofs = readRecords(data).filter(r => r.opcode === 0x0809)
  bofs[sheet ? 1 : 0].data.writeUInt16LE(version)
  entry.content = data
  return new Uint8Array(CFB.write(doc, { type: "buffer" })).buffer
}

test("0x1001은 저장된 값이 있어도 부분 결과를 반환하지 않는다", async () => {
  const file = workbook(0x1001)
  for (const read of [parse, parseXls]) {
    const r = await read(file, { sheetCells: true, pages: [1], charts: true })
    assert.equal(r.success, false)
    assert.equal(r.fileType, "xls")
    assert.equal(r.code, "UNSUPPORTED_FORMAT")
    assert.match(r.error!, /0x1001.*XLSX/)
    assert.equal(r.markdown, undefined)
    assert.equal(r.blocks, undefined)
    assert.equal(r.sheetCells, undefined)
  }
  assert.throws(() => parseXlsDocumentSync(file), /0x1001/)
})

test("CLI와 MCP는 0x1001을 확장자와 관계없이 거절하고 결과 파일을 만들지 않는다", async () => {
  await withRoot(async root => {
    const data = Buffer.from(workbook(0x1001))
    for (const ext of ["nxl", "CELL", "xls"]) {
      const input = join(root, "자료." + ext)
      const output = join(root, "결과.md")
      writeFileSync(input, data)
      const stdout: string[] = []
      const ok = await convertFiles([input], { silent: true, output }, s => stdout.push(s), undefined, () => {})
      assert.equal(ok, false)
      assert.equal(JSON.parse(stdout.join("")).code, "UNSUPPORTED_FORMAT")
      assert.equal(existsSync(output), false)
      const reply = await call("parse_document", { file_path: input })
      assert.equal(reply.isError, true)
      assert.match(reply.text, /0x1001.*XLSX/)
    }
  })
})

test("BIFF8 안에서도 버전이 맞지 않는 시트의 칸은 해석하지 않는다", async () => {
  const result = await parse(workbook(0x1001, true), { sheetCells: true })
  assert.ok(result.success, result.error)
  assert.deepEqual(result.blocks.map(b => b.type), ["heading"])
  assert.deepEqual(result.sheetCells, [])
  assert.ok(result.warnings?.some(w => w.page === 1 && w.code === "PARTIAL_PARSE"))
})

test("BIFF8은 길이가 큰 레코드도 잘린 지점까지 보존한다", () => {
  const header = Buffer.of(0xfc, 0, 0, 0x80)
  for (const tail of [Buffer.of(1), Buffer.of(1, 0, 2, 0)]) {
    const [record] = readRecords(Buffer.concat([header, tail]))
    assert.deepEqual(record.data, tail)
  }
})

test("BIFF8은 알 수 없는 레코드를 건너뛰고 원래 위치에 있는 칸만 읽는다", async () => {
  const sheet = { name: "기존", records: [number(2, 0, 85), rec(0x7ffe, Buffer.alloc(8))] }
  const r = await parse(makeXls([sheet], [rec(0x7fff, Buffer.alloc(4))]))
  assert.ok(r.success, r.error)
  assert.equal(r.blocks[1].table?.cells[0][0].text, "85")
  assert.deepEqual(r.blocks[1].table?.sourceRows, [2])
  assert.equal(r.warnings, undefined)
})
