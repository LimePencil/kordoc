import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { parseXlsDocumentSync } from "../src/xls/parser.js"
import { label, makeXls, number, rec } from "./review51-xls.js"

function words(...values: number[]): Buffer {
  const data = Buffer.alloc(2 * values.length)
  values.forEach((value, i) => data.writeUInt16LE(value, 2 * i))
  return data
}
const eof = rec(0x000a)
const bof = (dt: number) => rec(0x0809, Buffer.concat([words(0x0600, dt), Buffer.alloc(12)]))
const wide = (s: string) => Buffer.concat([Buffer.of(1), Buffer.from(s, "utf16le")])

const obj = (ot: number, id: number) => rec(0x005d, Buffer.concat([words(0x15, 0x12, ot, id), Buffer.alloc(18)]))
const txo = (length: number) => rec(0x01b6, words(0, 0, 0, 0, 0, length, 16, 0, 0))
const text = (ot: number, id: number, s: string) => [
  obj(ot, id), txo(s.length), rec(0x003c, wide(s)), rec(0x003c, words(0, 0, 0, 0, s.length, 0, 0, 0)),
]
const note = (row: number, col: number, id: number) =>
  rec(0x001c, Buffer.concat([words(row, col, 0, id, 1), wide("윤"), Buffer.of(0)]))

test("BIFF8 메모는 선택한 시트의 같은 번호 개체에 붙이고 글상자만 본문에 넣는다", async () => {
  const file = makeXls([{ name: "A", records: [...text(6, 1, "앞 시트"), ...text(25, 2, "앞 메모"), note(0, 0, 2)] }, { name: "B", records: [
    number(0, 0, 7), ...text(25, 2, "윤:\r\n검토 요청"), ...text(7, 3, "단추"),
    obj(6, 4), txo(6), rec(0x003c, Buffer.from("\x00$<u>")), rec(0x003c, wide("안내")),
    ...text(25, 5, "빈 칸"), note(0, 0, 2), note(8, 2, 5),
  ] }])
  const r = await parse(file, { pages: 2 })
  assert.ok(r.success, r.error)
  assert.deepEqual(r.memos?.map(m => [m.author, m.anchor, m.text]), [["윤", "7", "검토 요청"], ["윤", "C9", "빈 칸"]])
  assert.deepEqual(r.blocks.filter(b => b.type === "paragraph").map(b => [b.pageNumber, b.text]), [[2, "\\$\\<u>안내"]])
  assert.doesNotMatch(r.markdown, /검토 요청|앞 시트|앞 메모|단추|빈 칸/)
  assert.match((await parse(file, { memos: true, pages: 2 })).markdown, /검토 요청/)
})

// [MS-XLS] 2.4.254 SeriesText, 2.2.3.2 Chart Data Cache
const seriesText = (s: string, compressed = false) =>
  rec(0x100d, Buffer.concat([Buffer.of(0, 0, s.length), compressed ? Buffer.from("\x00" + s) : wide(s)]))
const cache = (id: number) => rec(0x1065, words(id))
const chart = [
  rec(0x1002, Buffer.alloc(16)), rec(0x1033), rec(0x1003, words(3, 1, 2, 2, 1, 0)),
  rec(0x1033), rec(0x1051, words(0x100, 0, 0, 0)), seriesText("Sales", true), rec(0x1045, words(0)), rec(0x1034),
  seriesText("실적 $<u>"), rec(0x1034), rec(0x0200, Buffer.alloc(14)),
  cache(1), number(1, 0, 3.25), number(0, 0, 0), cache(2), label(0, 0, "봄"), label(1, 0, "겨울"), cache(3),
]

test("내장 차트의 제목과 저장 계열만 선택해 읽고 시트 표의 칸과 섞지 않는다", async () => {
  const embedded = [
    seriesText("차트 바깥"), obj(5, 1), bof(0x20), number(0, 0, 10001),
    bof(0x20), seriesText("중첩"), eof, rec(0x100d, words(0, 0x0104, 65)), ...chart, eof,
  ]
  const file = makeXls([{ name: "A", records: [number(0, 0, 7), ...embedded, label(1, 0, "끝")] }])
  const plain = await parse(file)
  const r = await parse(file, { charts: true })
  assert.ok(r.success, r.error)
  assert.doesNotMatch(plain.markdown, /Sales|실적|겨울|3\.25/)
  assert.equal((await parse(file, { charts: true, layoutTables: "keep" })).markdown, plain.markdown)
  assert.deepEqual(r.blocks.filter(b => b.table), plain.blocks.filter(b => b.table))
  assert.match(r.markdown, /Sales/)
  assert.match(r.markdown, /실적 \\\$\\<u>/)
  assert.match(r.markdown, /겨울.*3\.25/)
  assert.match(r.markdown, /봄.*0/)
  assert.doesNotMatch(r.markdown, /차트 바깥|중첩|10001/)
})

test("BIFF8 차트 시트는 옵션을 켰을 때만 원래 쪽 번호로 저장된 글과 값을 낸다", async () => {
  const file = makeXls([{ name: "A", records: [] }, { name: "B", dt: 2, bofType: 0x20, records: chart }])
  const r = await parse(file, { charts: true, pages: 2 })
  assert.ok(r.success, r.error)
  assert.match(r.markdown, /Sales/)
  assert.ok(r.blocks.every(b => b.pageNumber === 2 && !b.table))
  assert.equal(r.warnings, undefined)
  assert.equal((await parse(file, { pages: 2 })).markdown, "## B")
})

test("BIFF8 글상자와 차트가 시트 글자 예산을 넘으면 도형 글을 빼고 알린다", () => {
  const file = makeXls([{ name: "A", records: [number(0, 0, 7), ...text(6, 1, "한도 초과"), obj(5, 2), bof(0x20), ...chart, eof] }])
  const r = parseXlsDocumentSync(file, { charts: true }, undefined, { left: 2 })
  assert.ok(r.warnings?.some(w => w.page === 1 && /글자 예산/.test(w.message)))
  assert.doesNotMatch(r.markdown, /한도 초과|실적|Sales|3\.25/)
})

test("같은 번호의 항목도 차트 계열마다 자기 이름, 항목, 값으로 읽는다", async () => {
  const series = (name: string, data = true) => [
    rec(0x1003, words(3, 1, 1, 1, 1, 0)), rec(0x1033), rec(0x1051, words(0x100, 0, 0, 0)),
    seriesText(name), rec(data ? 0x1045 : 0x104a, words(0)), rec(0x1034),
  ]
  const records = [
    ...series("예산"), ...series("오차", false), ...series("결산"),
    cache(1), number(0, 2, 13), number(0, 1, 9999), number(0, 0, 21), number(1, 2, Infinity),
    cache(2), label(0, 0, "상반기"), label(0, 2, "하반기"), cache(3),
  ]
  const file = makeXls([{ name: "A", dt: 2, bofType: 0x20, records }])
  const r = await parse(file, { charts: true })
  assert.ok(r.success, r.error)
  assert.match(r.markdown, /계열 1 · 예산\s+상반기 · 21/)
  assert.match(r.markdown, /계열 3 · 결산\s+하반기 · 13/)
  assert.doesNotMatch(r.markdown, /9999|Infinity/)
})
