import assert from "node:assert/strict"
import { readFile, writeFile } from "node:fs/promises"
import { join } from "node:path"
import { test } from "node:test"
import type { DocChunk } from "../src/chunks.js"
import { call, withRoot } from "./review46-mcp.js"

test("parse_chunks의 JSON 들여쓰기는 한셀 값 안의 줄·문단 구분자를 보존한다", async () => {
  const input = await readFile(new URL("./fixtures/cell/ledger-native.cell", import.meta.url))
  const original = Buffer.from("Example link", "utf16le")
  const offset = input.indexOf(original)
  const label = "서울\u2028강남 부산\u2029연제!"
  assert.ok(offset >= 0)
  assert.equal(Buffer.byteLength(label, "utf16le"), original.length)
  input.write(label, offset, "utf16le")
  await withRoot(async root => {
    const file_path = join(root, "주소.cell")
    await writeFile(file_path, input)
    const response = await call("parse_chunks", { file_path, include_table_cells: true })
    assert.ok(!response.isError, response.text)
    const chunks: DocChunk[] = JSON.parse(response.text)
    assert.ok(chunks.some(c => c.table?.cells?.flat().includes(label)), response.text)
  })
})
