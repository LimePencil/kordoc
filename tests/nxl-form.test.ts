import { test } from "node:test"
import assert from "node:assert/strict"
import { spawnSync } from "node:child_process"
import { readFile, stat, writeFile } from "node:fs/promises"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import { Command } from "commander"
import { registerDocCommands } from "../src/cli/commands-docs.js"
import { markdownToHwpx, parse } from "../src/index.js"
import { call, withRoot } from "./review46-mcp.js"
import { inlineCell, makeXlsx } from "./review46-ooxml.js"

const missing = '<c r="B2" t="s"><v>99</v></c>'
const sheet = (b2: string) => makeXlsx([{ name: "개인정보시트", rows:
  `<row r="1">${inlineCell("A1", "성명")}${inlineCell("B1", "과정")}</row>` +
  `<row r="2">${inlineCell("A2", "김하늘")}${b2}</row>`,
}])
const form = async () => Buffer.from(await markdownToHwpx("| 성명 |  |\n|---|---|\n| 과정 |  |\n"))
const CLI = fileURLToPath(new URL("../src/cli.ts", import.meta.url))
const run = (...args: string[]) => spawnSync(process.execPath, ["--import", "tsx", CLI, ...args], { encoding: "utf8", timeout: 60_000 })

for (const [ext, partial] of [["CELL", false], ["nxl", true]] as const) {
  test(`parse_form: .${ext} 서식과 페이지 응답 모두 부분 읽기 때만 경고`, async () => {
    await withRoot(async root => {
      const file_path = join(root, "서식." + ext)
      await writeFile(file_path, await makeXlsx([{ name: "신청서", rows:
        `<row r="1">${inlineCell("A1", "성명")}${inlineCell("B1", "김하늘")}</row>` +
        `<row r="2">${inlineCell("A2", "주소")}${partial ? missing : inlineCell("B2", "서울")}</row>`,
      }]))
      for (const field_offset of [undefined, 0]) {
        const r = await call("parse_form", { file_path, field_offset })
        assert.ok(!r.isError, r.text)
        const data = JSON.parse(r.text)
        assert.equal(data.fields[0].value, "김하늘")
        if (partial) assert.equal(data.warnings[0].code, "PARTIAL_PARSE")
        else assert.ok(!("warnings" in data))
      }
      const fill = await call("fill_form", { file_path, fields: { 성명: "이바다" }, output_format: "markdown" })
      assert.ok(fill.isError)
      assert.match(fill.text, /지원하지 않는 확장자/)
    })
  })

  test(`fill_form rows_file: .${ext} 명단에서 HWPX 생성, 경고에도 시트명과 값을 싣지 않는다`, async () => {
    await withRoot(async root => {
      const file_path = join(root, "서식.hwpx"), rows_file = join(root, "명단." + ext), output_dir = join(root, "결과")
      const input = await sheet(partial ? missing : inlineCell("B2", "컴퓨터교육"))
      await writeFile(file_path, await form())
      await writeFile(rows_file, input)
      const r = await call("fill_form", { file_path, rows_file, output_dir })
      assert.ok(!r.isError, r.text)
      assert.match(r.text, /성명 1\/1/)
      assert.equal(r.text.includes("일부"), partial, r.text)
      assert.doesNotMatch(r.text, /김하늘|개인정보시트|컴퓨터교육/)
      const result = await parse(join(output_dir, "김하늘.hwpx"))
      assert.ok(result.success && result.markdown.includes("김하늘"))
      assert.deepEqual(await readFile(rows_file), input)
    })
  })
}

test("CLI fill --rows: 부분 읽기는 시트명과 값 없이 표준 오류에 알린다", async t => {
  await withRoot(async root => {
    const file = join(root, "서식.hwpx"), rows = join(root, "명단.cell")
    await writeFile(file, await form())
    await writeFile(rows, await sheet(missing))
    const cli = new Command()
    registerDocCommands(cli)
    let stderr = ""
    t.mock.method(process.stderr, "write", (line: string) => { stderr += line; return true })
    await cli.parseAsync(["fill", file, "--rows", rows, "--out-dir", join(root, "결과")], { from: "user" })
    assert.match(stderr, /일부/)
    assert.doesNotMatch(stderr, /김하늘|개인정보시트/)
  })
})

test("CLI fill --rows --dry-run: 일괄 생성을 거절하고 결과 폴더도 만들지 않는다", async () => {
  await withRoot(async root => {
    const file = join(root, "서식.hwpx"), rows = join(root, "명단.cell"), dir = join(root, "결과")
    await writeFile(file, await form())
    await writeFile(rows, await sheet(inlineCell("B2", "교육")))
    const r = run("fill", file, "--rows", rows, "--out-dir", dir, "--dry-run")
    assert.equal(r.status, 1, r.stderr)
    assert.match(r.stderr, /--rows.*--dry-run/)
    await assert.rejects(stat(dir), { code: "ENOENT" })
  })
})

test("fill_form rows_file: 부분 읽기로 첫 행이 사라지면 개인 행을 열 이름으로 쓰지 않는다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "서식.hwpx"), rows_file = join(root, "명단.cell"), output_dir = join(root, "결과")
    await writeFile(file_path, await form())
    await writeFile(rows_file, await makeXlsx([{ name: "개인정보시트", rows:
      '<row r="1"><c r="A1" t="s"><v>99</v></c></row>' +
      `<row r="2">${inlineCell("A2", "김하늘")}</row><row r="3">${inlineCell("A3", "이바다")}</row>`,
    }]))
    const r = await call("fill_form", { file_path, rows_file, output_dir })
    assert.ok(r.isError, r.text)
    assert.match(r.text, /첫 행/)
    assert.doesNotMatch(r.text, /김하늘|이바다|개인정보시트/)
    await assert.rejects(stat(output_dir), { code: "ENOENT" })
  })
})

const dropped = { name: "개인정보시트", rows:
  '<row r="1"><c r="A1" t="s"><v>99</v></c></row>' +
  `<row r="2">${inlineCell("A2", "김하늘")}</row>`,
}

for (const tool of ["CLI", "MCP"]) {
  test(`${tool}: 첫 시트의 열 이름이 사라져도 뒤 시트 명단으로 파일을 만들지 않는다`, async () => {
    await withRoot(async root => {
      const file_path = join(root, "서식.hwpx"), rows_file = join(root, "명단.cell"), output_dir = join(root, "결과")
      await writeFile(file_path, await form())
      await writeFile(rows_file, await makeXlsx([dropped, { name: "예전명단", rows:
        `<row r="1">${inlineCell("A1", "성명")}</row><row r="2">${inlineCell("A2", "이바다")}</row>`,
      }]))
      let message: string
      if (tool === "CLI") {
        const r = run("fill", file_path, "--rows", rows_file, "--out-dir", output_dir)
        assert.equal(r.status, 1, r.stderr)
        message = r.stderr
      } else {
        const r = await call("fill_form", { file_path, rows_file, output_dir })
        assert.ok(r.isError, r.text)
        message = r.text
      }
      assert.match(message, /첫 행/)
      assert.doesNotMatch(message, /김하늘|이바다|개인정보시트|예전명단/)
      await assert.rejects(stat(output_dir), { code: "ENOENT" })
    })
  })
}

test("fill_form rows_file: 뒤 시트의 부분 읽기는 첫 시트의 빈 첫 줄에 영향을 주지 않는다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "서식.hwpx"), rows_file = join(root, "명단.cell"), output_dir = join(root, "결과")
    await writeFile(file_path, await form())
    await writeFile(rows_file, await makeXlsx([{ name: "명단", rows:
      `<row r="2">${inlineCell("A2", "성명")}</row><row r="3">${inlineCell("A3", "이바다")}</row>`,
    }, dropped]))
    const r = await call("fill_form", { file_path, rows_file, output_dir })
    assert.ok(!r.isError, r.text)
    assert.doesNotMatch(r.text, /김하늘|이바다|개인정보시트/)
    const result = await parse(join(output_dir, "이바다.hwpx"))
    assert.ok(result.success && result.markdown.includes("이바다"))
  })
})

test("fill_form rows_file: 앞 빈 행이 있는 정상 명단을 읽고 건너뛴 행은 원본 번호로 보고한다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "서식.hwpx"), rows_file = join(root, "명단.nxl"), output_dir = join(root, "결과")
    await writeFile(file_path, await form())
    await writeFile(rows_file, await makeXlsx([{ name: "명단", rows:
      `<row r="2">${inlineCell("A2", "성명")}${inlineCell("B2", "비고")}</row>` +
      `<row r="3">${inlineCell("A3", "김하늘")}</row><row r="5">${inlineCell("B5", "이바다")}</row>` +
      `<row r="6">${inlineCell("A6", "  ")}</row><row r="8">${inlineCell("B8", "박구름")}</row>`,
    }]))
    const r = await call("fill_form", { file_path, rows_file, output_dir })
    assert.ok(!r.isError, r.text)
    assert.match(r.text, /명단 3줄/)
    assert.match(r.text, /엑셀 행 번호\): 5, 8/, r.text)
    assert.doesNotMatch(r.text, /김하늘|이바다|박구름/)
  })
})

test("fill_form rows_file: CSV 빈 줄을 걸러도 원래 행 번호를 알린다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "서식.hwpx"), rows_file = join(root, "명단.csv"), output_dir = join(root, "결과")
    await writeFile(file_path, await form())
    await writeFile(rows_file, "성명,비고\n김하늘,\n,\n,이바다\n")
    const r = await call("fill_form", { file_path, rows_file, output_dir })
    assert.ok(!r.isError, r.text)
    assert.match(r.text, /엑셀 행 번호\): 4/, r.text)
  })
})

const datedForm = (partial: boolean) => makeXlsx([{ name: "비공개일정", rows:
  `<row r="1">${inlineCell("A1", "성명")}${inlineCell("B1", "김하늘")}</row>` +
  `<row r="2">${inlineCell("A2", "날짜")}${partial ? missing : inlineCell("B2", "2025.1.6 개최")}</row>`,
}])

const sparseForm = () => {
  const cols = ["", "A", "B"].flatMap(prefix => [..."ABCDEFGHIJKLMNOPQRSTUVWXYZ"].map(c => prefix + c))
  return makeXlsx([
    { name: "신청서", rows: `<row r="1">${inlineCell("A1", "성명")}${inlineCell("B1", "김하늘")}</row>` },
    { name: "비공개일정", rows: cols.map((col, i) => `<row r="${i + 1}">${inlineCell(col + (i + 1), "회의")}</row>`).join("") },
  ])
}

test("parse_form: 표가 문단이 된 시트의 경고를 전체 응답과 쪽 응답에 남긴다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "서식.cell")
    await writeFile(file_path, await sparseForm())
    for (const field_offset of [undefined, 0]) {
      const r = await call("parse_form", { file_path, field_offset })
      assert.ok(!r.isError, r.text)
      const data = JSON.parse(r.text)
      assert.equal(data.fields[0].value, "김하늘")
      assert.equal(data.warnings?.[0].code, "TRUNCATED_TABLE")
      assert.equal(data.warnings[0].page, 2)
      assert.equal(data.warnings[0].sheetIssue, "grid")
    }
  })
})

test("CLI fill --dry-run: 필드 목록과 채우기 계획에 표 경고를 시트명 없이 남긴다", async () => {
  await withRoot(async root => {
    const file = join(root, "서식.cell")
    await writeFile(file, await sparseForm())
    for (const opts of [[], ["-f", "성명=이바다"]]) {
      const r = run("fill", file, "--dry-run", ...opts)
      assert.equal(r.status, 0, r.stderr)
      assert.doesNotMatch(r.stderr + r.stdout, /비공개일정/)
      const { warnings } = JSON.parse(r.stdout)
      assert.equal(warnings?.[0].code, "TRUNCATED_TABLE")
      assert.equal(warnings[0].page, 2)
    }
  })
})

for (const tool of ["CLI", "MCP"]) {
  test(`${tool} lint: 부분 읽기로 날짜 지적이 사라져도 게이트는 통과하지 않는다`, async () => {
    await withRoot(async root => {
      const file_path = join(root, "서식.nxl")
      const lint = async (gate: boolean) => {
        if (tool === "CLI") {
          const r = run("lint", file_path, "--json", ...(gate ? ["--gate"] : []))
          assert.doesNotMatch(r.stderr + r.stdout, /비공개일정|김하늘/)
          const data = JSON.parse(r.stdout)
          assert.equal(r.status, data.summary.ok ? 0 : 1, r.stderr)
          return data
        }
        const r = await call("lint_document", { file_path, gate })
        assert.ok(!r.isError, r.text)
        assert.doesNotMatch(r.text, /비공개일정|김하늘/)
        return JSON.parse(r.text)
      }
      await writeFile(file_path, await datedForm(false))
      const invalid = await lint(true)
      assert.equal(invalid.findings[0].rule, "DATE_NO_SPACE")
      assert.deepEqual(invalid.summary, { total: 1, errors: 1, ok: false, gate: false })
      assert.ok(!("warnings" in invalid))

      await writeFile(file_path, await sheet(inlineCell("B2", "교육")))
      const clean = await lint(true)
      assert.deepEqual(clean.summary, { total: 0, errors: 0, ok: true, gate: true })
      assert.ok(!("warnings" in clean))

      await writeFile(file_path, await datedForm(true))
      const ordinary = await lint(false)
      assert.deepEqual(ordinary.summary, { total: 0, errors: 0, ok: true })
      assert.equal(ordinary.warnings[0].code, "PARTIAL_PARSE")
      const partial = await lint(true)
      assert.equal(partial.warnings[0].code, "PARTIAL_PARSE")
      assert.equal(partial.warnings[0].page, 1)
      assert.deepEqual(partial.findings, [])
      assert.deepEqual(partial.summary, { total: 0, errors: 0, ok: false, gate: false })

      await writeFile(file_path, await sparseForm())
      const truncated = await lint(true)
      assert.deepEqual(truncated.summary, { total: 0, errors: 0, ok: false, gate: false })
      assert.deepEqual(truncated.findings, [])
      const report = await lint(false)
      assert.deepEqual(report.summary, { total: 0, errors: 0, ok: true })
      for (const result of [truncated, report]) {
        assert.equal(result.warnings?.[0].code, "TRUNCATED_TABLE")
        assert.equal(result.warnings[0].page, 2)
      }
    })
  })
}

test("lint_document: XML 시트를 일부만 읽으면 게이트가 실패하고 실제 날짜 지적만 센다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "서식.cell")
    for (const value of ["회의", "2025.1.6 개최"]) {
      await writeFile(file_path, `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">
        <Worksheet><Table><Row><Cell><Data>${value}</Data></Cell></Row></Table></Worksheet></Workbook>`)
      const r = await call("lint_document", { file_path, gate: true })
      assert.ok(!r.isError, r.text)
      const data = JSON.parse(r.text)
      const count = value === "회의" ? 0 : 1
      assert.equal(data.warnings[0].code, "PARTIAL_PARSE")
      assert.deepEqual(data.summary, { total: count, errors: count, ok: false, gate: false })
      if (count) assert.equal(data.findings[0].rule, "DATE_NO_SPACE")
    }
  })
})

test("CLI lint --gate: 부분 읽기로 게이트가 실패하면 원본 확인 방법을 알린다", async () => {
  await withRoot(async root => {
    const file = join(root, "서식.nxl")
    await writeFile(file, await datedForm(true))
    const r = run("lint", file, "--gate")
    assert.equal(r.status, 1, r.stderr)
    assert.match(r.stderr, /PARTIAL_PARSE/)
    assert.match(r.stderr, /게이트 미통과.*원본/)
    assert.doesNotMatch(r.stderr + r.stdout, /비공개일정|김하늘/)
  })
})

for (const [cmd, ...opts] of [["fill", "--dry-run"], ["fill", "--dry-run", "-f", "날짜=오늘"]]) {
  test(`CLI ${cmd} ${opts.join(" ")}: 날짜를 읽지 못했으면 부분 읽기를 알린다`, async () => {
    await withRoot(async root => {
      const file = join(root, "서식.nxl")
      await writeFile(file, await datedForm(true))
      const r = run(cmd, file, ...opts)
      assert.equal(r.status, 0, r.stderr)
      assert.doesNotMatch(r.stderr + r.stdout, /비공개일정/)
      const data = JSON.parse(r.stdout)
      assert.equal(data.warnings?.[0].code, "PARTIAL_PARSE")
      assert.equal(data.warnings[0].page, 1)
    })
  })
}

test("CLI fill --dry-run: 필드가 하나도 남지 않으면 실패 원인과 함께 부분 읽기를 알린다", async () => {
  await withRoot(async root => {
    const file = join(root, "서식.nxl")
    await writeFile(file, await makeXlsx([{ name: "비공개일정", rows: `<row r="2">${missing}</row>` }]))
    const r = run("fill", file, "--dry-run")
    assert.equal(r.status, 1)
    assert.match(r.stderr, /서식 필드/)
    assert.match(r.stderr, /PARTIAL_PARSE/)
    assert.doesNotMatch(r.stderr, /비공개일정/)
  })
})

test("MCP 시트 숫자 표시 옵션은 전체와 지정 쪽에만 적용하고 수식 원문을 내지 않는다", async () => {
  await withRoot(async root => {
    const file_path = join(root, "금액.cell")
    const rows = '<row r="1"><c r="A1" s="1"><f>1/4</f><v>0.25</v></c></row>'
    const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="10"/></cellXfs></styleSheet>'
    await writeFile(file_path, await makeXlsx([{ name: "비율", rows }], { files: { "xl/styles.xml": styles } }))
    for (const tool of ["parse_document", "parse_pages"]) {
      const args = { file_path, ...(tool === "parse_pages" ? { pages: "1" } : {}) }
      const base = await call(tool, args)
      assert.match(base.text, /0\.25/)
      const display = await call(tool, { ...args, xlsx_format: true })
      assert.ok(!display.isError, display.text)
      assert.match(display.text, /25\.00%/)
      assert.doesNotMatch(display.text, /1\/4|sheetCells/)
    }
  })
})
