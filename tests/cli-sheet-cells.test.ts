import { test } from "node:test"
import assert from "node:assert/strict"
import { spawnSync } from "node:child_process"
import { mkdtempSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import { toParseOptions } from "../src/cli/parse-worker-v2.js"
import { parse } from "../src/parse.js"
import { makeXlsx } from "./review46-ooxml.js"

const cli = fileURLToPath(new URL("../src/cli.ts", import.meta.url))
function run(...args: string[]) {
  return spawnSync(process.execPath, ["--import", "tsx", cli, ...args], { encoding: "utf8", timeout: 30_000 })
}

test("--sheet-cells 는 JSON 전용이고 마크다운·청크 요청은 변환 전에 거절한다", () => {
  for (const flags of [[], ["--format", "chunks"]]) {
    const r = run("시트.cell", "--sheet-cells", ...flags)
    assert.equal(r.status, 1)
    assert.equal(r.stdout, "")
    assert.match(r.stderr, /--sheet-cells.*--format json/)
  }
})

test("--sheet-cells --xlsx-format 의 JSON 은 같은 옵션의 parse 결과와 같고 수식은 마크다운에 섞이지 않는다", async t => {
  const dir = mkdtempSync(join(tmpdir(), "kordoc-cells-"))
  t.after(() => rmSync(dir, { recursive: true, force: true }))
  const file = join(dir, "시트.cell")
  const rows = '<row r="1"><c r="A1" s="1"><f>1/4</f><v>0.25</v></c></row>'
  const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="10"/></cellXfs></styleSheet>'
  writeFileSync(file, await makeXlsx([{ name: "시트", rows }], { files: { "xl/styles.xml": styles } }))
  const defaults = run(file, "--format", "json")
  assert.equal(defaults.status, 0, defaults.stderr)
  assert.equal(JSON.parse(defaults.stdout).sheetCells, undefined)
  assert.doesNotMatch(defaults.stdout, /1\/4/)

  const r = run(file, "--format", "json", "--sheet-cells", "--xlsx-format")
  assert.equal(r.status, 0, r.stderr)
  const json = JSON.parse(r.stdout)
  const expected = await parse(file, { sheetCells: true, xlsxFormat: true })
  assert.ok(expected.success)
  assert.deepEqual(json, JSON.parse(JSON.stringify(expected)))
  assert.doesNotMatch(json.markdown, /1\/4/)
})

test("워커는 sheetCells·xlsxFormat 의 true·false·생략을 구분하고 문자열은 거절한다", () => {
  const filePath = "/a.nxl"
  assert.deepEqual(toParseOptions({}, filePath), { filePath })
  for (const options of [{ sheetCells: true, xlsxFormat: false }, { sheetCells: false, xlsxFormat: true }]) {
    assert.deepEqual(toParseOptions(options, filePath), { filePath, ...options })
  }
  for (const key of ["sheetCells", "xlsxFormat"]) {
    assert.throws(() => toParseOptions({ [key]: "false" }, filePath), { code: "INVALID_OPTIONS" })
  }
})
