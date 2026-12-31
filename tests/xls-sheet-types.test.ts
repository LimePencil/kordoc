import { test } from "node:test"
import assert from "node:assert/strict"
import { parse } from "../src/index.js"
import { label, makeXls, number, rec } from "./review51-xls.js"
import { labelSst, sstOne } from "./review56-ooxml-xls.js"

const chart = { name: "매출 추이", dt: 2, bofType: 0x20, records: [number(0, 0, 12345)] }
const blank = { name: "빈 시트", records: [] }

test("XLS 차트만 있어도 시트 이름과 쪽 번호를 내고 차트 내용이 빠졌다고 알린다", async () => {
  const r = await parse(makeXls([chart]))
  assert.ok(r.success)
  assert.equal(r.pageCount, 1)
  assert.deepEqual(r.pages, [{ pageNumber: 1, markdown: "## 매출 추이" }])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
  assert.match(r.warnings![0].message, /차트/)
})

test("XLS 지원하지 않는 종류와 BOF가 맞지 않는 시트도 이름만 남기고 원래 번호로 경고한다", async () => {
  const progress: number[] = []
  const r = await parse(makeXls([
    { ...chart, dt: 6, bofType: 0x06, name: "모듈" },
    blank,
    { ...chart, dt: 0 },
    { name: "내역", records: [label(0, 0, "자료")] },
  ]), { onProgress: n => progress.push(n) })
  assert.ok(r.success)
  assert.deepEqual(r.pages?.map(p => p.pageNumber), [1, 2, 3, 4])
  assert.deepEqual(r.blocks.filter(b => b.type === "heading").map(b => b.text), ["모듈", "빈 시트", "매출 추이", "내역"])
  assert.deepEqual(r.blocks.filter(b => b.type === "table").map(b => b.pageNumber), [4])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"], [3, "PARTIAL_PARSE"]])
  assert.deepEqual(progress, [1, 2, 3, 4])
})

test("XLS 매크로 시트에서 저장한 칸과 수식 결과만 읽고, 선택하지 않은 차트는 경고하지 않는다", async () => {
  // HYPERLINK 수식의 토큰에 든 주소와 글은 결과가 아니다. 첫 칸만 STRING 결과가 저장돼 있다.
  const str = (s: string) => Buffer.concat([Buffer.from([0x17, s.length, 0]), Buffer.from(s)])
  const tokens = Buffer.concat([str("https://example.org/"), str("token"), Buffer.from([0x42, 2, 0x67, 1])])
  const formula = (row: number, cached: boolean) => {
    const d = Buffer.alloc(22)
    d.writeUInt16LE(row, 0)
    d[6] = cached ? 0 : 3
    d.writeUInt16LE(0xffff, 12)
    d.writeUInt16LE(tokens.length, 20)
    return rec(0x0006, Buffer.concat([d, tokens]))
  }
  const records = [label(0, 0, "종류"), formula(1, true), rec(0x0207, Buffer.from("\x05\x00\x00saved")), formula(2, false), number(3, 0, 42)]
  const r = await parse(makeXls([chart, { name: "계산", dt: 1, bofType: 0x40, records }, blank]), { pages: 2 })
  assert.ok(r.success)
  assert.equal(r.pageCount, 3)
  assert.deepEqual(r.pages?.map(p => p.pageNumber), [2])
  assert.equal(r.blocks[0].text, "계산")
  assert.deepEqual(r.blocks[1].table?.cells.flat().map(c => c.text), ["종류", "saved", "42"])
  assert.equal(r.warnings, undefined)
})

for (const [name, cell] of [
  ["없는 공유 문자열 번호", labelSst(0, 0, 1)],
  ["잘린 LABELSST", rec(0x00fd, Buffer.alloc(9))],
] as const) {
  test(`XLS ${name}가 있는 시트만 경고하고 빈 공유 문자열과 옆 칸은 그대로 읽는다`, async () => {
    const file = makeXls([
      { name: "정상", records: [labelSst(0, 0, 0), number(0, 1, 17)] },
      { name: "손상", records: [cell, number(0, 1, 41)] },
    ], sstOne(0, 1))
    const r = await parse(file)
    assert.ok(r.success, r.error)
    assert.deepEqual(r.blocks.flatMap(b => b.table?.cells[0].map(c => c.text) ?? []), ["17", "41"])
    assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[2, "PARTIAL_PARSE"]])
    const clean = await parse(file, { pages: 1 })
    assert.ok(clean.success, clean.error)
    assert.equal(clean.warnings, undefined)
  })
}

const missing = { name: "손상", lbPlyPos: 0xffffffff, records: [] }

test("XLS 잘린 시트 목록 항목 뒤의 시트는 원래 쪽 번호로만 읽는다", async () => {
  const short = rec(0x0085, Buffer.of(0, 0, 0, 0, 0, 0, 1))
  const file = makeXls([{ name: "B", records: [label(0, 0, "B 전용")] }], [short])
  const full = await parse(file)
  assert.ok(full.success, full.error)
  assert.equal(full.pageCount, 2)
  assert.deepEqual(full.pages, [{ pageNumber: 2, markdown: "## B\n\nB 전용" }])
  assert.deepEqual(full.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
  assert.equal((await parse(file, { pages: 1 })).code, "CORRUPTED")
  const second = await parse(file, { pages: 2 })
  assert.deepEqual(second.pages, full.pages)
  assert.equal(second.warnings, undefined)
})

test("XLS 시트 목록이나 모든 시트 BOF가 빠졌으면 빈 성공으로 돌려주지 않는다", async () => {
  for (const file of [makeXls([]), makeXls([missing])]) {
    const r = await parse(file)
    assert.equal(r.success, false)
    assert.equal(r.code, "CORRUPTED")
  }
  const encrypted = await parse(makeXls([], [rec(0x002f)]))
  assert.equal(encrypted.success, false)
  assert.equal(encrypted.code, "ENCRYPTED")
})

test("XLS 일부 BOF가 없어도 빈 시트는 읽고, 범위 밖 선택도 손상으로 보지 않는다", async () => {
  const file = makeXls([missing, blank])
  const r = await parse(file)
  assert.ok(r.success)
  assert.deepEqual(r.pages, [{ pageNumber: 2, markdown: "## 빈 시트" }])
  assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
  const outside = await parse(file, { pages: 3 })
  assert.ok(outside.success)
  assert.equal(outside.markdown, "")
})

const displacedFirstTab = makeXls([
  { name: "A", dt: 1, bofType: 0x40, lbPlyPos: pos => pos + 1, records: [] },
  { name: "B", dt: 1, bofType: 0x40, records: [label(0, 0, "B 전용")] },
])

test("XLS 잘못된 시트 위치를 복구할 때 다른 시트의 BOF를 가져오지 않는다", async () => {
  const r = await parse(displacedFirstTab)
  assert.ok(r.success)
  assert.deepEqual(r.blocks.filter(b => b.type === "heading").map(b => [b.pageNumber, b.text]), [[2, "B"]])
  assert.match(r.pages![0].markdown, /B 전용/)
  assert.deepEqual(r.warnings?.map(w => [w.page, w.code]), [[1, "PARTIAL_PARSE"]])
})

test("XLS 선택한 시트 BOF가 없거나 다음 BOF가 선택 밖 시트의 것이면 손상으로 알린다", async () => {
  for (const file of [displacedFirstTab, makeXls([missing])]) {
    const r = await parse(file, { pages: 1 })
    assert.equal(r.success, false)
    assert.equal(r.code, "CORRUPTED")
  }
})

test("XLS 다른 시트가 가리키지 않는 가까운 BOF로는 여전히 복구한다", async () => {
  const r = await parse(makeXls([{ name: "A", lbPlyPos: pos => pos - 1, records: [label(0, 0, "복구")] }]))
  assert.ok(r.success)
  assert.match(r.markdown, /복구/)
})

test("XLS 두 시트 주소가 함께 밀려도 앞 시트가 다음 시트의 내용을 가져오지 않는다", async () => {
  const shifted = (delta: number) => makeXls(["A", "B"].map(name => ({
    name, lbPlyPos: (pos: number) => pos + delta, records: [label(0, 0, name + " 전용")],
  })))
  const r = await parse(shifted(-1))
  assert.deepEqual(r.pages, [{ pageNumber: 1, markdown: "## A\n\nA 전용" }, { pageNumber: 2, markdown: "## B\n\nB 전용" }])
  for (const pages of [undefined, 1, 2]) {
    const broken = await parse(shifted(1), { pages })
    assert.equal(broken.code, "CORRUPTED")
  }
})

test("XLS 시트의 EOF가 없어 BOF가 연달아 나와도 잘못된 위치에서 다음 BOF로 넘어가지 않는다", async () => {
  const next = rec(0x0809, Buffer.of(0, 6, 0x10, 0, ...Buffer.alloc(12)))
  const file = makeXls([{ name: "A", lbPlyPos: pos => pos + 1, records: [next, label(0, 0, "다른 시트")] }])
  assert.equal((await parse(file)).code, "CORRUPTED")
})

for (const { name, dt, bofType, a, b } of [
  { name: "정확한 위치", dt: 0, bofType: 0x10, a: 0, b: 0 },
  { name: "서로 다른 위치에서 복구한 일반 시트", dt: 0, bofType: 0x10, a: 1, b: 2 },
  { name: "같은 위치에서 복구한 매크로 시트", dt: 1, bofType: 0x40, a: 1, b: 1 },
]) {
  test(`XLS 같은 BOF를 가리키는 뒤 시트만 골라도 앞 시트의 값을 내지 않는다 — ${name}`, async () => {
    const file = makeXls([
      { name: "A", dt, bofType, lbPlyPos: pos => pos - a, records: [label(0, 0, "A 전용")] },
      { name: "B", dt, bofType, lbPlyPos: (_, first) => first - b, records: [label(0, 0, "B 전용")] },
      blank,
    ])
    const full = await parse(file)
    assert.ok(full.success)
    assert.match(full.markdown, /A 전용/)
    const progress: number[] = []
    const mixed = await parse(file, { pages: "2-3", onProgress: page => progress.push(page) })
    assert.ok(mixed.success)
    assert.deepEqual(mixed.pages, [{ pageNumber: 3, markdown: "## 빈 시트" }])
    assert.deepEqual(mixed.warnings, full.warnings)
    assert.deepEqual(mixed.warnings?.map(w => [w.page, w.code]), [[2, "PARTIAL_PARSE"]])
    assert.match(mixed.warnings![0].message, /앞 시트 "A" 와 같은 시트 자리/)
    assert.deepEqual(progress, [2, 3])
    const duplicate = await parse(file, { pages: 2 })
    assert.equal(duplicate.success, false)
    assert.equal(duplicate.code, "CORRUPTED")
  })
}

test("XLS BOF와 종류가 맞지 않는 앞 항목은 같은 위치의 워크시트를 가리지 않는다", async () => {
  const r = await parse(makeXls([
    { name: "A", dt: 2, records: [label(0, 0, "자료")] },
    { name: "B", records: [], lbPlyPos: (_, first) => first },
  ]), { pages: 2 })
  assert.ok(r.success)
  assert.match(r.markdown, /자료/)
  assert.equal(r.warnings, undefined)
})

test("XLS 차트와 일반 시트 이름의 첨자·밑줄 표지와 달러는 원문 글자로 보존한다", async () => {
  const file = makeXls([{ ...chart, name: "C<sub>1" }, { ...blank, name: "$<sup>2</sup><u>" }])
  const names = ["C\\<sub>1", "\\$\\<sup>2\\</sup>\\<u>"]
  for (const scriptTags of [false, true]) {
    const r = await parse(file, { scriptTags })
    assert.ok(r.success, r.error)
    assert.deepEqual(r.blocks.map(b => b.text), names)
    assert.deepEqual(r.pages?.map(p => p.markdown), names.map(name => `## ${name}`))
    assert.deepEqual(r.markdown.split(/\n+/), names.map(name => `## ${name}`))
    assert.match(r.warnings![0].message, /"C<sub>1"/)
  }
})
