import { test } from "node:test"
import assert from "node:assert/strict"
import { readRoster } from "../src/form/batch.js"
import { parse } from "../src/index.js"
import { label, makeXls, mergeCells, rec } from "./review51-xls.js"

test("XLS: 마지막 섹터에 패딩이 없어도 Workbook 끝의 칸과 병합을 읽는다", async () => {
  const tail = [label(1, 0, "합계"), ...mergeCells([[1, 1, 0, 1]])]
  const file = makeXls([{ name: "S", records: [label(0, 0, "가".repeat(2048)), label(0, 1, "값"), ...tail] }])
  const end = Buffer.concat([...tail, rec(0x000a)])
  const at = Buffer.from(file).indexOf(end)
  assert.ok(at > 0)
  const result = await parse(file.slice(0, at + end.length))
  assert.ok(result.success)
  const cell = result.blocks.find(b => b.type === "table")?.table?.cells[1]?.[0]
  assert.equal(cell?.text, "합계")
  assert.equal(cell.colSpan, 2)
  assert.match(result.markdown, /합계/)
})

test("XLS: 수식과 저장된 결과 문자열 사이에 Table 레코드가 있어도 읽는다", async () => {
  const formula = Buffer.alloc(27)
  formula.writeUInt16LE(0xffff, 12) // 문자열 결과
  formula.writeUInt16LE(5, 20)
  formula[22] = 0x02 // PtgTbl
  const records = [
    rec(0x0006, formula),
    rec(0x0236, Buffer.alloc(16)),
    rec(0x0207, Buffer.from([2, 0, 0, 79, 75])),
    label(1, 0, "다음"),
  ]
  const result = await parse(makeXls([{ name: "S", records }]))
  assert.ok(result.success)
  const table = result.blocks.find(b => b.type === "table")?.table
  assert.deepEqual(table?.cells.map(row => row[0].text), ["OK", "다음"])
  assert.match(result.markdown, /OK/)
})

test("XLS: CONTINUE까지 읽어도 잘린 수식 결과 문자열은 건너뛰고 해당 쪽만 경고한다", async () => {
  const formula = Buffer.alloc(22)
  formula.writeUInt16LE(0xffff, 12)
  const cached = (length: number, ...rest: Buffer[]) => [
    rec(0x0006, formula), rec(0x0207, Buffer.concat([Buffer.of(length, 0, 1), Buffer.from("금액", "utf16le")])),
    ...rest, label(1, 0, "다음"),
  ]
  const tail = rec(0x003c, Buffer.of(0, 49, 50))
  const file = makeXls([
    { name: "정상", records: cached(4, tail) },
    { name: "잘림", records: cached(4) },
    { name: "이어진 글 잘림", records: cached(5, tail) },
  ])
  const r = await parse(file)
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.flatMap(b => b.table?.cells.map(row => row[0].text) ?? []), ["금액12", "다음", "다음", "다음"])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[2, "PARTIAL_PARSE"], [3, "PARTIAL_PARSE"]])
  assert.equal((await parse(file, { pages: 1 })).warnings, undefined)
})

test("XLS: 수식 결과 String이 빠진 시트만 경고하고 다음 시트를 명단으로 쓰지 않는다", async () => {
  const formula = (code: number) => {
    const data = Buffer.alloc(22)
    data[6] = code
    data.writeUInt16LE(0xffff, 12)
    return rec(0x0006, data)
  }
  const file = makeXls([
    { name: "누락", records: [formula(0), label(1, 0, "FIRST")] },
    { name: "명단", records: [label(0, 0, "성명"), label(1, 0, "SECOND")] },
    { name: "빈 결과", records: [formula(3), label(1, 0, "다음")] },
    { name: "빈 문자열", records: [formula(0), rec(0x0207, Buffer.alloc(3)), label(1, 0, "끝")] },
  ])
  const r = await parse(file)
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.flatMap(b => b.table?.cells.map(row => row[0].text) ?? []), ["FIRST", "성명", "SECOND", "다음", "끝"])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
  assert.equal((await parse(file, { pages: [2, 3, 4] })).warnings, undefined)
  await assert.rejects(readRoster(file, ".nxl"), /첫 행/)
})

test("XLS: 값이 잘린 첫 칸의 시트와 행을 알리고 다음 사람을 열 이름으로 쓰지 않는다", async () => {
  const formula = Buffer.alloc(22)
  formula.writeUInt16LE(0xffff, 12)
  const broken = [
    rec(0x0204, Buffer.concat([Buffer.alloc(6), Buffer.of(2, 0, 1)])),
    rec(0x0006, Buffer.alloc(13)), rec(0x0203, Buffer.alloc(13)), rec(0x027e, Buffer.alloc(9)),
    rec(0x0205, Buffer.alloc(7)), rec(0x00bd, Buffer.alloc(11)), rec(0x00fd, Buffer.alloc(9)),
    rec(0x0006, formula), rec(0x00fd, Buffer.alloc(10)),
  ]
  const file = makeXls(broken.map((first, i) => ({
    name: "명단" + i, records: [first, label(1, 0, "김하늘"), label(2, 0, "다음")],
  })))
  const r = await parse(file)
  assert.ok(r.success, r.error)
  assert.deepEqual(r.warnings?.map(w => [w.page, w.row, w.code]), broken.map((_, i) => [i + 1, 1, "PARTIAL_PARSE"]))
  await assert.rejects(readRoster(file, ".nxl"), /첫 행/)
})

test("XLS: 잘린 LABEL의 일부를 이름으로 내지 않고 다음 칸은 그대로 읽는다", async () => {
  const short = rec(0x0204, label(1, 0, "홍길동").subarray(4, -4))
  const file = makeXls([{ name: "S", records: [label(0, 0, "성명"), short, label(2, 0, "다음")] }])
  const r = await parse(file)
  assert.ok(r.success, r.error)
  assert.doesNotMatch(r.markdown, /홍/)
  assert.deepEqual(r.warnings?.map(w => [w.page, w.row, w.code]), [[1, 2, "PARTIAL_PARSE"]])
  assert.deepEqual((await readRoster(file, ".nxl")).rows, [["다음"]])
})

test("XLS: LABEL의 CONTINUE에서 글자 폭이 바뀌어도 이어 읽고 빈 글은 경고하지 않는다", async () => {
  const prefix = "가".repeat(4107)
  const records = [
    rec(0x0204, label(0, 0, prefix + "ABC").subarray(4, -6)),
    rec(0x003c, Buffer.of(0, 65, 66, 67)), label(1, 0, ""), label(2, 0, "다음"),
  ]
  const r = await parse(makeXls([{ name: "S", records }]))
  assert.ok(r.success, r.error)
  assert.equal(r.warnings, undefined)
  const cells = r.blocks.find(b => b.table)?.table?.cells
  assert.equal(cells?.[0][0].text.slice(-4), "가ABC")
  assert.equal(cells?.[1][0].text, "다음")
})

test("XLS: RSTRING의 글꼴 구간을 글과 구분하고 깨진 구간은 경고한다", async () => {
  const rich = (row: number, text: string, runs: number) =>
    rec(0x00d6, Buffer.concat([label(row, 0, text).subarray(4), Buffer.of(runs, 0, 0, 0, 0, 0)]))
  const records = [rich(0, "성명", 1), rich(1, "홍길동", 1), rich(2, "잘림", 2), label(3, 0, "다음")]
  const r = await parse(makeXls([{ name: "S", records }]))
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.find(b => b.table)?.table?.cells.map(row => row[0].text), ["성명", "홍길동", "다음"])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.row, w.code]), [[1, 3, "PARTIAL_PARSE"]])
})

test("XLS: 수식 배열이 CONTINUE로 이어져도 저장한 문자열을 읽되 다음 칸의 결과는 가져오지 않는다", async () => {
  const header = Buffer.alloc(22)
  header.writeUInt16LE(0xffff, 12)
  const tokens = Buffer.of(0x20, 0, 0, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x1e, 1, 0, 0x42, 3, 29, 0)
  header.writeUInt16LE(tokens.length, 20)
  const entry = Buffer.from("\x02\x05\x00\x00SAVED")
  const body = Buffer.concat([header, tokens, Buffer.of(0, 0x8d, 3), ...Array(909).fill(entry)])
  const cached = rec(0x0207, Buffer.from("\x05\x00\x00SAVED"))
  const records = [rec(6, body), rec(0x003c, entry), cached]
  body.writeUInt16LE(1, 0)
  records.push(rec(6, body), rec(0x003c, entry), label(2, 0, "다음"), cached)
  const r = await parse(makeXls([{ name: "S", records }]))
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.find(b => b.table)?.table?.cells.map(row => row[0].text), ["SAVED", "다음"])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.row, w.code]), [[1, 2, "PARTIAL_PARSE"]])
})

test("XLS: MULRK의 끝 열과 값 개수가 달라도 완전한 숫자는 살리고 그 시트만 경고한다", async () => {
  const file = makeXls([0, 1, 2].map(last => ({
    name: "S" + last,
    records: [rec(0x00bd, Buffer.of(0, 0, 0, 0, 0, 0, 10, 0, 0, 0, 0, 0, 14, 0, 0, 0, last, 0))],
  })))
  const r = await parse(file)
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.flatMap(b => b.table?.cells.map(row => row.map(c => c.text)) ?? []),
    [["2", "3"], ["2", "3"], ["2", "3"]])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.row, w.code]), [[1, 1, "PARTIAL_PARSE"], [3, 1, "PARTIAL_PARSE"]])
  assert.equal((await parse(file, { pages: 2 })).warnings, undefined)
})

test("XLS: UTF-16 LABEL의 글자 수 뒤에 붙은 NUL 한 글자만 종결자로 허용한다", async () => {
  const withTail = (row: number, text: string, tail: number) =>
    rec(0x0204, Buffer.concat([label(row, 0, text).subarray(4), Buffer.of(0, tail)]))
  const records = [withTail(0, "성명", 0), withTail(1, "김하늘", 0), withTail(2, "오류", 1), label(3, 0, "다음")]
  const r = await parse(makeXls([{ name: "S", records }]))
  assert.ok(r.success, r.error)
  assert.deepEqual(r.blocks.find(b => b.table)?.table?.cells.map(row => row[0].text), ["성명", "김하늘", "다음"])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.row, w.code]), [[1, 3, "PARTIAL_PARSE"]])
})
