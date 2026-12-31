/**
 * 61차: XLSX·XLS 시각 서식 칸(h:mm·h:mm:ss·AM/PM·h"시" mm"분" 처럼 날짜 없는 시각)이 "1899-12-31T09:30:00" 같은 날짜시각 글로 나왔다
 * (문서 수합 중 발견). 엑셀 화면처럼 서식대로 "9:30"·"오후 3:05:00"·"9시 30분" 으로 낸다. 날짜 + 시각 서식은 그대로 ISO 날짜시각.
 */
import { test } from "node:test"
import assert from "node:assert/strict"
import JSZip from "jszip"
import { parse, parseXlsx } from "../src/index.js"
import { classifyDateFormat, dateKindOfFmt, dateSerialToIso } from "../src/xlsx/parser.js"
import { formats, makeXls, number } from "./review51-xls.js"

async function xlsx(formats: string[], builtin: number[], values: number[]): Promise<ArrayBuffer> {
  const zip = new JSZip()
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`)
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`)
  const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")
  const ids = [...formats.map((_, k) => 164 + k), ...builtin]
  zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
    + `<numFmts count="${formats.length}">${formats.map((f, k) => `<numFmt numFmtId="${164 + k}" formatCode="${esc(f)}"/>`).join("")}</numFmts>`
    + `<cellXfs count="${ids.length + 1}"><xf numFmtId="0"/>${ids.map(id => `<xf numFmtId="${id}"/>`).join("")}</cellXfs></styleSheet>`)
  const col = (k: number) => String.fromCharCode(65 + k)
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">`
    + values.map((v, k) => `<c r="${col(k)}1" s="${k + 1}"><v>${v}</v></c>`).join("") + `</row></sheetData></worksheet>`)
  return zip.generateAsync({ type: "arraybuffer" })
}

test("XLSX 시각만 든 서식 칸은 엑셀 화면처럼 서식대로(초·오전/오후 포함)", async () => {
  const formats = ["h:mm", "hh:mm:ss", "[$-412]AM/PM h:mm:ss", `h"시" mm"분"`, "[$-409]h:mm AM/PM;@", "mm:ss.00", "h:mm;@"]
  const values = [0.3958333333333333, 45306.5, 0.6300925925925925, 0.3958333333333333, 0.75, 0.000123, 0.999999,
    // 내장 18·20·21·32 와 날짜 + 시각(22)
    0.375, 0.375, 0.5625, 0.5625, 45306.5]
  const r = await parseXlsx(await xlsx(formats, [18, 20, 21, 32, 22], values))
  assert.equal(r.success, true)
  if (!r.success) return
  const cells = r.blocks.find(b => b.type === "table")!.table!.cells[0].map(c => c.text)
  assert.deepEqual(cells, [
    "9:30", "12:00:00", "오후 3:07:20", "9시 30분", "6:00 PM", "00:10.63", "0:00",
    "9:00 오전", "9:00", "13:30:00", "13시 30분", "2024-01-15T12:00:00",
  ])
})

test("분류: y·d 없는 h·s 서식은 시각, 날짜 + 시각은 그대로 datetime, 경과 시간은 elapsed", () => {
  assert.equal(classifyDateFormat("h:mm"), "time:h:mm")
  assert.equal(classifyDateFormat("[$-412]AM/PM h:mm"), "time:[$-412]AM/PM h:mm")
  assert.equal(classifyDateFormat("yyyy-mm-dd hh:mm:ss"), "datetime")
  assert.equal(classifyDateFormat("m/d h:mm AM/PM"), "datetime")
  assert.equal(classifyDateFormat("[h]:mm"), "elapsed")
  assert.equal(classifyDateFormat("yyyy-mm-dd"), "date")
  // XLS 도 같은 함수(내장 번호·FORMAT 레코드 서식)를 쓴다
  assert.equal(dateKindOfFmt(20, new Map()), "time:h:mm")
  assert.equal(dateKindOfFmt(22, new Map()), "datetime")
  assert.equal(dateSerialToIso(0.5, false, dateKindOfFmt(21, new Map())!), "12:00:00")
  assert.equal(dateSerialToIso(1.25, true, dateKindOfFmt(20, new Map())!), "6:00", "날짜 체계와 무관하게 하루 안 시각")
})

for (const type of ["XLSX", "XLS"]) {
  async function check(cases: [string, number, string][]) {
    const codes = cases.map(([code]) => code)
    const data = type === "XLSX" ? await xlsx(codes, [], cases.map(([, v]) => v))
      : makeXls([{ name: "근무표", records: cases.map(([, v], i) => number(0, i, v, i + 1)) }], formats(codes))
    const r = await parse(data)
    assert.ok(r.success)
    assert.deepEqual(r.blocks.find(b => b.type === "table")?.table?.cells[0].map(c => c.text), cases.map(([, , text]) => text))
  }

  test(`${type} 시각 앞의 월·요일을 분이나 글자로 읽지 않는다`, () => check([
    ['mm"월" h:mm', 46370.5, "12월 12:00"],
    ['mm"월" h:mm', 45306.5, "01월 12:00"],
    ["aaa h:mm", 46370.5, "월 12:00"],
    ['[$-412]m"월" aaaa AM/PM h"시" mm"분";@', 45306.5625, "1월 월요일 오후 1시 30분"],
    ['"aaa" h:mm', 46370.5, "aaa 12:00"],
    ["\\a\\a\\a mm:ss", 45306.5625, "aaa 30:00"],
    ["yyyy-mm-dd hh:mm", 46370.5, "2026-12-14T12:00:00"],
  ]))

  test(`${type} 1900년 기준 첫날 전 시각은 1월로 표시한다`, () => check([
    ['mm"월" h:mm', 0.625, "01월 15:00"],
    ['m"월" "aaa" h:mm', 0, "1월 aaa 0:00"],
    ["hh:mm:ss\\ \\Am/\\Pm", 0.625, "15:00:00 A1/P1"],
    ["yyyy-mm-dd hh:mm", 0.625, "1899-12-31T15:00:00"],
  ]))

  test(`${type} 경과 시간은 서식에 적힌 소수 초까지 반올림하고 24시간을 넘겨 센다`, () => check([
    ["h:mm:ss.000", 0.375 / 86400, "0:00:00.375"],
    ["[h]:mm:ss.000", 0.375 / 86400, "00:00:00.375"],
    ["[h]:mm:ss.000", 1.5 + 0.375 / 86400, "36:00:00.375"],
    ["[mm]:ss.00", 1.5 + 0.378 / 86400, "36:00:00.38"],
    ["[ss].0", 1 - 0.01 / 86400, "24:00:00.0"],
    ["[h]:mm:ss", 1.5, "36:00:00"],
    ['[h]:mm:ss".000"', 1.5 + 0.375 / 86400, "36:00:00"],
  ]))
}

test("월과 요일이 시각과 함께 있을 때 1900년 2월 29일과 1904년 기준을 반영한다", () => {
  const kind = classifyDateFormat('mm"월" aaa h:mm')!
  assert.equal(dateSerialToIso(0.625, true, kind), "01월 금 15:00")
  assert.equal(dateSerialToIso(60.5, false, kind), "02월 수 12:00")
  assert.equal(dateSerialToIso(60.5, true, kind), "03월 화 12:00")
  assert.equal(dateSerialToIso(60.9999999, false, kind), "03월 목 0:00")
})
