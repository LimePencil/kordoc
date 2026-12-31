import { test } from "node:test"
import assert from "node:assert/strict"
import { copyFileSync, existsSync, readFileSync, writeFileSync } from "node:fs"
import { join } from "node:path"
import { convertFiles } from "../src/cli/convert.js"
import { call, withRoot } from "./review46-mcp.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"

const budget = new URL("./fixtures/xls/budget.xls", import.meta.url)
const minutes = new URL("./fixtures/xls/minutes.xls", import.meta.url)

for (const [fixture, name, cell] of [
  [budget, "budget.nxl", "2025년도 부서별 예산"],
  [minutes, "minutes.NXL", "본관 3층 대회의실"],
] as const) {
  test(`MCP reads BIFF8 cells and detects XLS in ${name}`, async () => {
    await withRoot(async root => {
      const file = join(root, name)
      copyFileSync(fixture, file)

      const parsed = await call("parse_document", { file_path: file })
      assert.ok(!parsed.isError, parsed.text)
      assert.ok(parsed.text.includes("포맷: XLS"), parsed.text)
      assert.ok(parsed.text.includes(cell), parsed.text)

      const detected = await call("detect_format", { file_path: file })
      assert.equal(detected.text, `${file}: xls`)
    })
  })
}

test("MCP compares two .nxl workbooks", async () => {
  await withRoot(async root => {
    const original = join(root, "budget.nxl"), revised = join(root, "minutes.NXL")
    copyFileSync(budget, original)
    copyFileSync(minutes, revised)

    const compared = await call("compare_documents", { file_path_a: original, file_path_b: revised })
    assert.ok(!compared.isError, compared.text)
    assert.match(compared.text, /2025년 예산/)
    assert.match(compared.text, /회의록/)
  })
})

test("MCP rejects unsupported content in an .nxl file", async () => {
  await withRoot(async root => {
    const file = join(root, "plain.nxl")
    writeFileSync(file, "This is plain text.")

    const parsed = await call("parse_document", { file_path: file })
    assert.equal(parsed.isError, true)
    assert.match(parsed.text, /지원하지 않는 파일 형식/)
  })
})

test("MCP patch_document keeps its default extension guard for .nxl", async () => {
  await withRoot(async root => {
    const file = join(root, "budget.nxl"), output = join(root, "edited.hwpx")
    copyFileSync(budget, file)

    const patched = await call("patch_document", { file_path: file, edited_markdown: "수정", output_path: output })
    assert.equal(patched.isError, true)
    assert.match(patched.text, /지원하지 않는 확장자입니다: \.nxl/)
    assert.equal(existsSync(output), false)
  })
})

test("CLI -o refuses to overwrite an .NXL workbook with Markdown", async () => {
  await withRoot(async root => {
    const input = join(root, "budget.nxl"), output = join(root, "minutes.NXL")
    const original = readFileSync(minutes)
    copyFileSync(budget, input)
    writeFileSync(output, original)

    const json: string[] = []
    const ok = await convertFiles([input], { silent: true, format: "markdown", output }, text => json.push(text))
    assert.equal(ok, false)
    assert.equal(JSON.parse(json.join("")).success, false)
    assert.deepEqual(readFileSync(output), original)
  })
})

for (const ext of ["cell", "CELL"]) {
  for (const format of ["xls", "xlsx"]) {
    test(`MCP and CLI read ${format.toUpperCase()} in .${ext}`, async () => {
      await withRoot(async root => {
        const file = join(root, `workbook.${ext}`)
        const cell = format === "xls" ? "2025년도 부서별 예산" : "공급 물량"
        if (format === "xls") copyFileSync(budget, file)
        else writeFileSync(file, await makeXlsx([{ name: "재고", rows: `<row r="1">${inlineCell("A1", cell)}</row>` }]))

        const detected = await call("detect_format", { file_path: file })
        assert.equal(detected.text, `${file}: ${format}`)
        const parsed = await call("parse_document", { file_path: file })
        assert.ok(!parsed.isError, parsed.text)
        assert.ok(parsed.text.includes(`포맷: ${format.toUpperCase()}`), parsed.text)
        assert.ok(parsed.text.includes(cell), parsed.text)

        const stdout: string[] = []
        assert.equal(await convertFiles([file], { silent: true, format: "json" }, text => stdout.push(text)), true)
        const result = JSON.parse(stdout.join(""))
        assert.equal(result.fileType, format)
        assert.ok(result.markdown.includes(cell), result.markdown)
      })
    })
  }
}

test("MCP patch_document rejects a .CELL input", async () => {
  await withRoot(async root => {
    const file = join(root, "budget.CELL"), output = join(root, "edited.hwpx")
    copyFileSync(budget, file)

    const patched = await call("patch_document", { file_path: file, edited_markdown: "수정", output_path: output })
    assert.equal(patched.isError, true)
    assert.match(patched.text, /지원하지 않는 확장자입니다: \.cell/)
    assert.equal(existsSync(output), false)
  })
})

test("CLI -o refuses to create or overwrite a .cell workbook with Markdown", async () => {
  await withRoot(async root => {
    const input = join(root, "budget.xls")
    const existing = join(root, "minutes.CELL"), missing = join(root, "new.cell")
    const original = readFileSync(minutes)
    copyFileSync(budget, input)
    writeFileSync(existing, original)

    for (const output of [existing, missing]) {
      const stdout: string[] = []
      assert.equal(await convertFiles([input], { silent: true, format: "markdown", output }, text => stdout.push(text)), false)
      assert.equal(JSON.parse(stdout.join("")).success, false)
    }
    assert.deepEqual(readFileSync(existing), original)
    assert.equal(existsSync(missing), false)
  })
})
