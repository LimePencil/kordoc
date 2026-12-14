import assert from "node:assert/strict"
import { describe, it } from "node:test"
import { parse } from "../src/index.js"
import { cliOcrEngineOptions } from "../src/cli/convert.js"
import { builtinOcrConfig } from "../src/ocr/pdf-ocr.js"
import { validateOcrOptions } from "../src/ocr/options.js"
import { WatermarkFilter } from "../src/ocr/watermark.js"
import { imagePdf } from "./fixtures/sdk-docs.js"

const side = 600
const pos = (x: number, y: number) => (y * side + x) * 4

function sheet(tint = [196, 196, 196], length = 200) {
  const data = new Uint8Array(side * side * 4).fill(255)
  for (let x = 150; x < 150 + length; x++) {
    for (let y = 450 - x; y < 450 - x + 12; y++) data.set(tint, pos(x, y))
  }
  // 얇은 검은 획과 점이 연한 획을 지난다.
  for (let x = 20; x < 580; x++) data.set([15, 15, 15], pos(x, 255))
  data.set([32, 32, 32], pos(200, 252))
  return data
}

describe("스캔 워터마크 전처리", () => {
  it("옵션을 켰을 때만 활성화하고 잘못된 값은 거부한다", () => {
    assert.equal(builtinOcrConfig({ ocr: true }).watermark, undefined)
    assert.equal(builtinOcrConfig({ ocrWatermark: true }).watermark, true)
    assert.equal(cliOcrEngineOptions({ ocrWatermark: true }).ocrWatermark, true)
    assert.match(validateOcrOptions({ ocrWatermark: "on" as never })!, /ocrWatermark/)
  })

  it("원본과 어두운 획은 그대로 두고 회색·유색의 넓은 사선만 밝힌다", () => {
    for (const tint of [[196, 196, 196], [250, 155, 160], [160, 155, 250]]) {
      const data = sheet(tint)
      const before = data.slice()
      const out = new WatermarkFilter().apply(data, side, side)
      assert.deepEqual(data, before)
      assert.ok(out[pos(200, 251)] >= 250)
      assert.equal(out[pos(200, 252)], 32)
      assert.equal(out[pos(200, 255)], 15)
    }
  })

  it("유색 막과 농도가 맞는 겹친 잉크만 보정한다", () => {
    const data = sheet([248, 156, 158])
    data.set([126, 34, 36], pos(201, 251))
    data.set([34, 36, 75], pos(202, 251))
    const out = new WatermarkFilter().apply(data, side, side)
    assert.deepEqual([...out.slice(pos(201, 251), pos(202, 251))], [56, 56, 56, 255])
    assert.deepEqual([...out.slice(pos(202, 251), pos(203, 251))], [34, 36, 75, 255])
  })

  it("연한 표 선·직사각형 채움에는 원본을 돌려준다", () => {
    const data = sheet([], 0)
    for (let y = 40; y < 570; y++) for (let x = 40; x < 550; x++) {
      if ((x >= 100 && x < 230 && y >= 90 && y < 200) || x % 90 === 0 || y % 60 === 0) {
        data.set([200, 200, 200], pos(x, y))
      }
    }
    assert.equal(new WatermarkFilter().apply(data, side, side), data)
  })

  it("작은 획의 반복 근거는 같은 문서·판형에서만 쓴다", () => {
    const data = sheet([195, 195, 195], 22)
    const filter = new WatermarkFilter()
    assert.equal(filter.apply(data, side, side), data)
    assert.notEqual(filter.apply(data, side, side), data)
    assert.equal(new WatermarkFilter().apply(data, side, side), data)
    filter.apply(new Uint8Array(400 * 400 * 4).fill(255), 400, 400)
    assert.equal(filter.apply(data, side, side), data)
  })

  for (const pdf of [false, true]) it(`${pdf ? "스캔 PDF" : "PNG"}: 외부 제공자에만 보정본을 넘기고 pageImages는 유지한다`, async t => {
    const sharp = await import("sharp").then(m => m.default).catch(() => null)
    if (!sharp || (pdf && !await import("@hyzyla/pdfium").catch(() => null))) return t.skip("optional dependencies")
    const img = sharp(sheet(), { raw: { width: side, height: side, channels: 4 } })
    const buf = pdf ? imagePdf(await img.jpeg({ quality: 98 }).toBuffer(), side / 2, side / 2) : await img.png().toBuffer()
    const images: Uint8Array[] = [], rasters: Uint8Array[] = []
    for (const ocrWatermark of [false, true]) {
      const r = await parse(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length) as ArrayBuffer, {
        ocrWatermark, pageImages: true, ocr: async bytes => { images.push(bytes); return "본문" },
      })
      assert.ok(r.success, r.error)
      rasters.push(r.pageImages![0].data)
    }
    assert.equal(images.length, 2)
    assert.deepEqual(rasters[0], rasters[1])
    const pixel = async (bytes: Uint8Array) => {
      const { data, info } = await sharp(bytes).ensureAlpha().raw().toBuffer({ resolveWithObject: true })
      return data[(Math.round(info.height * 205 / side) * info.width + Math.round(info.width * 250 / side)) * 4]
    }
    assert.ok(await pixel(images[0]) < 210)
    assert.ok(await pixel(images[1]) > 240)
    assert.ok(await pixel(rasters[1]) < 210)
  })
})
