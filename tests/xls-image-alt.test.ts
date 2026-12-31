/**
 * XLS 그림 설명(imageAlt): 그림 도형 주·제3 속성표의 wzDescription(0x0381, [MS-ODRAW] 2.3.4.3)을 그림 블록 alt 와 "*그림: 설명*" 줄로.
 * 거르기는 다른 형식과 같은 cleanImageAlt.
 */
import { describe, it } from "node:test"
import assert from "node:assert/strict"
import { parse as parseAny } from "../src/index.js"
import type { ParseOptions } from "../src/types.js"

// 시트 그림은 xlsxImages 를 켰을 때만 낸다(끄면 출력 불변, review77-sheet-images). 여기 시험은 모두 켜고 본다
const parse = (b: ArrayBuffer, o?: ParseOptions) => parseAny(b, { xlsxImages: true, ...o })
import { label, makeXls, rec } from "./review51-xls.js"

const PNG = Buffer.from("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000d4944415478da63f8cfc0f01f0005000201a2f6e5d10000000049454e44ae426082", "hex")

function oa(ver: number, instance: number, type: number, ...data: Buffer[]): Buffer {
  const body = Buffer.concat(data)
  const h = Buffer.alloc(8)
  h.writeUInt16LE(ver | (instance << 4), 0)
  h.writeUInt16LE(type, 2)
  h.writeUInt32LE(body.length, 4)
  return Buffer.concat([h, body])
}

function store(): Buffer {
  const blip = oa(0, 0x6e0, 0xf01e, Buffer.alloc(16, 1), Buffer.from([0xff]), PNG)
  const d = Buffer.alloc(36)
  d[0] = 6
  d[1] = 6
  d.writeUInt32LE(blip.length - 8, 20)
  return oa(0xf, 0, 0xf000, oa(0xf, 1, 0xf001, oa(2, 6, 0xf007, d, blip)))
}

/** 속성표: 단순 속성(pib) + 복합 속성(글, 끝 NUL 포함 UTF-16LE). 복합 글은 항목 배열 뒤에 차례대로 */
function fopt(type: number, props: Array<[number, number | string]>): Buffer {
  const head = Buffer.alloc(props.length * 6)
  const complex: Buffer[] = []
  props.forEach(([id, v], k) => {
    if (typeof v === "number") { head.writeUInt16LE(id, k * 6); head.writeUInt32LE(v, k * 6 + 2); return }
    const s = Buffer.from(v + "\0", "utf16le")
    head.writeUInt16LE(id | 0x8000, k * 6)
    head.writeUInt32LE(s.length, k * 6 + 2)
    complex.push(s)
  })
  return oa(3, props.length, type, head, ...complex)
}

/** 그림 도형: 주 속성표에 pib(+설명), tertiary 를 주면 제3 속성표 설명 */
function picture(spid: number, primary?: string, tertiary?: string): Buffer {
  const fsp = Buffer.alloc(8)
  fsp.writeUInt32LE(spid, 0)
  fsp.writeUInt32LE(0xa00, 4)
  const props: Array<[number, number | string]> = [[0x4104, 1]]
  if (primary !== undefined) props.push([0x0381, primary])
  const kids = [oa(2, 75, 0xf00a, fsp), fopt(0xf00b, props)]
  if (tertiary !== undefined) kids.push(fopt(0xf122, [[0x0381, tertiary]]))
  return oa(0xf, 0, 0xf004, ...kids, oa(0, 0, 0xf011))
}

function dg(...shapes: Buffer[]): Buffer {
  const head = Buffer.alloc(8)
  head.writeUInt32LE(1024, 0)
  head.writeUInt32LE(0x5, 4)
  const group = oa(0xf, 0, 0xf003, oa(0xf, 0, 0xf004, oa(1, 0, 0xf009, Buffer.alloc(16)), oa(2, 0, 0xf00a, head)), ...shapes)
  return oa(0xf, 0, 0xf002, oa(0, 1, 0xf008, Buffer.alloc(8)), group)
}

const xls = (...shapes: Buffer[]) => makeXls([{ name: "S1", records: [label(0, 0, "본문"), rec(0x00ec, dg(...shapes))] }], [rec(0x00eb, store())])
const alts = (r: Awaited<ReturnType<typeof parse>>) => r.success ? r.blocks.filter(b => b.type === "image").map(b => b.alt ?? null) : []

describe("XLS imageAlt", () => {
  it("주 속성표의 설명을 그림 블록 alt 와 그림 자리 다음 줄로", async () => {
    const r = await parse(xls(picture(1025, "관인 날인 자리")), { imageAlt: true })
    assert.ok(r.success)
    assert.deepEqual(alts(r), ["관인 날인 자리"])
    assert.match(r.markdown, /!\[image\]\(image_001\.png\)\n\*그림: 관인 날인 자리\*/)
  })

  it("주 속성표에 없으면 제3 속성표의 설명", async () => {
    const r = await parse(xls(picture(1025, undefined, "조직도"), picture(1026, "주 설명", "제3 설명")), { imageAlt: true })
    assert.ok(r.success)
    assert.deepEqual(alts(r), ["조직도", "주 설명"])
  })

  it("끄면 출력 불변", async () => {
    const buf = xls(picture(1025, "관인 날인 자리"))
    const off = await parse(buf)
    assert.ok(off.success)
    assert.deepEqual(alts(off), [null])
    assert.doesNotMatch(off.markdown, /그림:/)
  })

  it("경로·그림 파일 이름·숫자만·기본 이름은 빼고, $·첨자 태그는 이스케이프", async () => {
    const r = await parse(xls(
      picture(1025, "C:\\Users\\kim\\Pictures\\seal.png"), picture(1026, "seal.jpg"), picture(1027, "123"), picture(1028, "Picture 3"),
      picture(1029, "단가 $5 와 H<sub>2</sub>O"),
    ), { imageAlt: true })
    assert.ok(r.success)
    assert.deepEqual(alts(r), [null, null, null, null, "단가 \\$5 와 H\\<sub>2\\</sub>O"])
  })

  it("images: false 여도 낸다", async () => {
    const r = await parse(xls(picture(1025, "로고")), { imageAlt: true, images: false })
    assert.ok(r.success)
    assert.equal(r.images, undefined)
    assert.deepEqual(alts(r), ["로고"])
  })
})

describe("XLS 도형의 그림 채우기", () => {
  const shape = (id: number, props: Array<[number, number | string]>, flags = 0xa00) => {
    const fsp = Buffer.alloc(8)
    fsp.writeUInt32LE(id)
    fsp.writeUInt32LE(flags, 4)
    return oa(0xf, 0, 0xf004, oa(2, 1, 0xf00a, fsp), fopt(0xf00b, props), oa(0, 0, 0xf011))
  }

  it("질감·그림 채우기와 일반 그림의 순서·설명은 각각 살리고 같은 원본 바이트는 한 번만 낸다", async () => {
    const buf = xls(
      shape(1025, [[0x180, 2], [0x4186, 1], [0x1bf, 0x150014], [0x381, "바탕 질감"]]),
      picture(1026, "원본 그림"),
      shape(1027, [[0x180, 3], [0x4186, 1], [0x381, "표지 채우기"]]),
    )
    const r = await parse(buf, { imageAlt: true })
    assert.ok(r.success)
    assert.deepEqual(alts(r), ["바탕 질감", "원본 그림", "표지 채우기"])
    assert.deepEqual(r.images?.map(i => Buffer.from(i.data)), [PNG])
    assert.deepEqual(alts(await parse(buf, { images: false })), [null, null, null])
    assert.deepEqual(alts(await parseAny(buf)), [])
  })

  it("무늬·꺼진 채우기·숨긴 도형과 그룹·잘못된 참조를 그림으로 세지 않고 pib를 우선한다", async () => {
    const fill = (id: number) => shape(id, [[0x180, 3], [0x4186, 1]])
    const buf = xls(
      shape(1025, [[0x180, 1], [0x4186, 1]]),
      shape(1026, [[0x180, 3], [0x4186, 1], [0x1bf, 0x100000]]),
      shape(1027, [[0x180, 3], [0x182, 0], [0x4186, 1]]),
      shape(1028, [[0x180, 3], [0x4186, 1], [0x3bf, 0x20002]]),
      shape(1029, [[0x180, 3], [0x4186, 1]], 0xa08),
      oa(0xf, 0, 0xf003, shape(1030, [[0x3bf, 0x20002]], 0x201), fill(1031)),
      shape(1032, [[0x180, 3], [0x186, 1]]),
      shape(1033, [[0x180, 3], [0x4186, 0]]),
      shape(1034, [[0x4104, 1], [0x180, 3], [0x4186, 9], [0x381, "원본"]]),
      oa(0xf, 0, 0xf003, shape(1035, [[0x3bf, 2]], 0x201), fill(1036)),
      shape(1037, [[0x180, 3], [0x186, "저장소 번호 아님"]]),
      shape(1038, [[0x4186, 1]]),
    )
    const r = await parse(buf, { imageAlt: true })
    assert.ok(r.success)
    assert.deepEqual(alts(r), ["원본", null])
    assert.ok(!r.warnings?.some(w => w.code === "SKIPPED_IMAGE"))
  })
})
