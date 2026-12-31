import { test } from "node:test"
import assert from "node:assert/strict"
import { spawnSync } from "node:child_process"
import { writeFile } from "node:fs/promises"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import { parse, type ParseOptions } from "../src/index.js"
import { toParseOptions } from "../src/cli/parse-worker-v2.js"
import { call, withRoot } from "./review46-mcp.js"
import { makeXlsx } from "./review46-ooxml.js"
import { makeXls, number } from "./review51-xls.js"

const pages = Array.from({ length: 144 }, (_, i) => i + 1)

function xml(count: number) {
  const ns = "urn:schemas-microsoft-com:office:spreadsheet"
  const sheets = Array.from({ length: count }, (_, i) =>
    `<Worksheet ss:Name="S${i + 1}"><Table><Row><Cell><Data ss:Type="Number">${i + 1}</Data></Cell></Row></Table></Worksheet>`)
  return Buffer.from(`<Workbook xmlns="${ns}" xmlns:ss="${ns}">${sheets.join("")}</Workbook>`)
}

const inputs = {
  XLSX: () => makeXlsx(pages.map(p => ({ name: "S" + p, rows: `<row r="1"><c r="A1"><v>${p}</v></c></row>` }))),
  BIFF8: () => makeXls(pages.map(p => ({ name: "S" + p, records: [number(0, 0, p)] }))),
  XML: () => xml(pages.length),
}

for (const [format, make] of Object.entries(inputs)) {
  test(`${format} allSheets는 시트 144개의 원본 순서·칸 값·진행률을 보존한다`, async () => {
    const file = await make()
    const progress: number[][] = []
    const r = await parse(file, { allSheets: true, sheetCells: true, onProgress: (n, total) => progress.push([n, total]) })
    assert.ok(r.success, r.error)
    assert.equal(r.pageCount, 144)
    assert.equal(r.metadata?.pageCount, 144)
    assert.deepEqual(progress, pages.map(p => [p, 144]))
    assert.deepEqual(r.pages, pages.map(p => ({ pageNumber: p, markdown: `## S${p}\n\n${p}` })))
    assert.deepEqual(r.sheetCells?.map(c => [c.pageNumber, c.row, c.col, c.raw]), pages.map(p => [p, 0, 0, p]))
    assert.ok(!r.warnings?.some(w => w.sheetIssue === "sheet-limit"))

    const defaults = await parse(file)
    assert.ok(defaults.success, defaults.error)
    assert.equal(defaults.pageCount, 100)
    assert.equal(defaults.warnings?.find(w => w.sheetIssue === "sheet-limit")?.nextPage, 101)
    assert.deepEqual(await parse(file, { allSheets: false }), defaults)
  })
}

test("클래스의 allSheets 설정과 취소 신호를 함께 주면 101번째 시트에서도 중단한다", async () => {
  const controller = new AbortController()
  class Options {
    get allSheets() { return true }
    signal = controller.signal
    onProgress(page: number) {
      if (page === 101) controller.abort(new Error("중단"))
    }
  }
  await assert.rejects(parse(xml(144), new Options()), /중단/)
})

test("allSheets가 1,000개를 넘으면 원본 시트 수와 다음 번호를 알려 범위로 이어 읽는다", async () => {
  const file = xml(1001)
  const r = await parse(file, { allSheets: true })
  assert.ok(r.success, r.error)
  assert.equal(r.pageCount, 1001)
  assert.equal(r.metadata?.pageCount, 1001)
  assert.equal(r.pages?.length, 1000)
  assert.equal(r.pages?.at(-1)?.pageNumber, 1000)
  const warning = r.warnings?.find(w => w.sheetIssue === "sheet-limit")
  assert.equal(warning?.code, "PARTIAL_PARSE")
  assert.equal(warning?.nextPage, 1001)
  const last = await parse(file, { allSheets: false, pages: warning.nextPage })
  assert.ok(last.success, last.error)
  assert.deepEqual(last.pages, [{ pageNumber: 1001, markdown: "## S1001\n\n1001" }])
})

test("라이브러리와 워커는 잘못된 allSheets 값과 pages 동시 요청을 거절한다", async () => {
  const file = xml(1)
  assert.equal(toParseOptions({ allSheets: true }, "/a.cell").allSheets, true)
  for (const options of [{ allSheets: "false" }, { allSheets: null }, { allSheets: 1 }, { allSheets: true, pages: "1" }]) {
    const r = await parse(file, options as ParseOptions)
    assert.ok(!r.success)
    assert.match(r.error, /allSheets/)
    assert.throws(() => toParseOptions(options, "/a.cell"), { code: "INVALID_OPTIONS" })
  }
})

test("CLI --all-sheets와 MCP all_sheets로 .nxl의 마지막 시트를 읽는다", async () => {
  await withRoot(async dir => {
    const file = join(dir, "자료.nxl")
    await writeFile(file, Buffer.from(inputs.BIFF8()))
    const cli = fileURLToPath(new URL("../src/cli.ts", import.meta.url))
    const run = (...args: string[]) => spawnSync(process.execPath, ["--import", "tsx", cli, file, "--all-sheets", "--silent", ...args], { encoding: "utf8", timeout: 30_000 })
    const r = run("--format", "json")
    assert.equal(r.status, 0, r.stderr)
    assert.deepEqual(JSON.parse(r.stdout).pages.at(-1), { pageNumber: 144, markdown: "## S144\n\n144" })
    const conflict = run("--pages", "1")
    assert.equal(conflict.status, 1)
    assert.match(conflict.stderr, /--all-sheets.*--pages/)
    const result = await call("parse_document", { file_path: file, all_sheets: true })
    assert.ok(!result.isError, result.text)
    assert.match(result.text, /## S144\n\n144/)
    await assert.rejects(call("parse_document", { file_path: file, all_sheets: "false" }))
  })
})
