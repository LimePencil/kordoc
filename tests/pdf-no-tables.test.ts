/**
 * #64 — PDF 표 감지 opt-out (`parse(buf, { tables: false })` · CLI `--no-tables`)
 *
 * 시각적 테두리 박스(시험지 안내문·보기 상자)가 선 기반 표로 잡히면 주변 본문이
 * 셀 매핑으로 끌려 들어가 읽기 순서가 뒤집히는데, 표 감지를 끌 방법이 없었다.
 * 끈 경로는 그리드·클러스터·한국어 특수표를 모두 건너뛰고 자연 읽기순 텍스트만 낸다.
 */

import { describe, it } from "node:test"
import assert from "node:assert/strict"
import { OPS } from "../src/pdf/ops.js"
import { extractPageBlocksWithLines } from "../src/pdf/page-blocks.js"
import { parsePdfDocument } from "../src/pdf/parser.js"
import type { NormItem } from "../src/pdf/text-line.js"

function ni(text: string, x: number, y: number, w: number, h = 10, fontSize = 10): NormItem {
  return { text, x, y, w, h, fontSize, fontName: "f1", isHidden: false }
}

function lineOpList(segs: Array<[number, number, number, number]>): { fnArray: number[]; argsArray: unknown[][] } {
  const fnArray: number[] = []
  const argsArray: unknown[][] = []
  for (const [x1, y1, x2, y2] of segs) {
    fnArray.push(OPS.constructPath)
    argsArray.push([[OPS.moveTo, OPS.lineTo], [x1, y1, x2, y2]])
    fnArray.push(OPS.stroke)
    argsArray.push([])
  }
  return { fnArray, argsArray }
}

/** 3행×2열 표 괘선 */
const GRID_SEGS: Array<[number, number, number, number]> = [
  [100, 550, 500, 550], [100, 600, 500, 600], [100, 650, 500, 650], [100, 700, 500, 700],
  [100, 550, 100, 700], [300, 550, 300, 700], [500, 550, 500, 700],
]

const cellItems = (): NormItem[] => [
  ni("구분", 110, 670, 30), ni("내용", 310, 670, 30),
  ni("항목A", 110, 615, 30), ni("1234", 310, 615, 30),
  ni("항목B", 110, 565, 30), ni("5678", 310, 565, 30),
]

function buildSyntheticPdf(contentStream: string, form = "", annotation = ""): ArrayBuffer {
  const annot = annotation ? `/Annots [<< /Type /Annot /Subtype /${annotation} /Rect [170 565 470 661] /AP << /N 6 0 R >> >>]` : ""
  const resources = form ? "/XObject << /Mark 6 0 R >> /ExtGState << /Fade << /ca 0.25 >> >>" : ""
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R /arXivStAmP 4 0 R >> /Properties << /WM << /Subtype /Watermark >> >> ${resources} >> /Contents 5 0 R ${annot} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    `<< /Length ${contentStream.length} >>\nstream\n${contentStream}\nendstream`,
  ]
  if (form) {
    objects.push(`<< /Type /XObject /Subtype /Form /BBox [0 -6 100 26] /Resources << /Font << /F1 4 0 R >> >> /Length ${form.length} >>\nstream\n${form}\nendstream`)
  }
  let pdf = "%PDF-1.4\n"
  const offsets: number[] = []
  for (let i = 0; i < objects.length; i++) {
    offsets.push(pdf.length)
    pdf += `${i + 1} 0 obj\n${objects[i]}\nendobj\n`
  }
  const xrefPos = pdf.length
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  for (const o of offsets) pdf += String(o).padStart(10, "0") + " 00000 n \n"
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF`
  const buf = Buffer.from(pdf, "latin1")
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer
}

/** 괘선 표(3행×2열)만 있는 PDF */
const tableOnlyPdf = () => buildSyntheticPdf(
  "1 w\n" +
  "100 550 m 500 550 l S\n100 600 m 500 600 l S\n100 650 m 500 650 l S\n100 700 m 500 700 l S\n" +
  "100 550 m 100 700 l S\n300 550 m 300 700 l S\n500 550 m 500 700 l S\n" +
  "BT /F1 10 Tf 110 665 Td (GUBUN) Tj ET\nBT /F1 10 Tf 310 665 Td (AMOUNT) Tj ET\n" +
  "BT /F1 10 Tf 110 615 Td (ALPHA) Tj ET\nBT /F1 10 Tf 310 615 Td (12345) Tj ET\n" +
  "BT /F1 10 Tf 110 565 Td (BRAVO) Tj ET\nBT /F1 10 Tf 310 565 Td (67890) Tj ET",
)

describe("#64 PDF 표 감지 opt-out", () => {
  it("기본값은 종전대로 괘선 그리드를 표로 낸다 (계약 불변)", () => {
    const blocks = extractPageBlocksWithLines(cellItems(), 1, lineOpList(GRID_SEGS), 612, 792)
    assert.ok(blocks.some(b => b.type === "table"), "기본 경로는 표 감지")
  })

  it("끄면 표 블록이 없고 셀 텍스트가 통째로 본문으로 남는다", () => {
    const blocks = extractPageBlocksWithLines(cellItems(), 1, lineOpList(GRID_SEGS), 612, 792, undefined, false)
    assert.ok(!blocks.some(b => b.type === "table"), "표 블록 없음")
    const text = blocks.map(b => b.text || "").join("\n")
    for (const t of ["구분", "내용", "항목A", "1234", "항목B", "5678"]) {
      assert.ok(text.includes(t), `${t} 유실: ${text}`)
    }
    // 같은 열 안에서는 위→아래 순서가 보존된다 (읽기 순서 역전 없음)
    assert.ok(text.indexOf("항목A") < text.indexOf("항목B"), text)
    assert.ok(text.indexOf("구분") < text.indexOf("항목A"), text)
  })

  it("parse 옵션 tables:false 가 마크다운 표 문법을 없앤다 (E2E)", async () => {
    const on = await parsePdfDocument(tableOnlyPdf())
    assert.ok(on.markdown.includes("|"), "기본 파싱은 마크다운 표를 낸다")

    const off = await parsePdfDocument(tableOnlyPdf(), { tables: false })
    assert.ok(!off.blocks.some(b => b.type === "table"), "표 블록 없음")
    assert.ok(!off.markdown.includes("|"), `표 문법 잔류: ${off.markdown}`)
    for (const t of ["GUBUN", "AMOUNT", "ALPHA", "12345", "BRAVO", "67890"]) {
      assert.ok(off.markdown.includes(t), `${t} 유실: ${off.markdown}`)
    }
  })
})

// #64와 달리 표 감지는 켜 둔다. 같은 제목과 세 행에 워터마크의 배치와 표현 방식만 바꾼다.
describe("PDF 텍스트 워터마크와 표 읽기 순서 (OCR 끔)", () => {
  const rows = [["Item A", "7001 USD"], ["Item B", "7002 USD"], ["Item C", "7003 USD"]]
  const body = "BT /F1 20 Tf 50 710 Td (DRAFT bulletin) Tj ET\n" +
    rows.map(([item, amount], i) => {
      const y = 620 - 27 * i
      return `BT /F1 11 Tf 50 ${y} Td (${item}) Tj ET\nBT /F1 11 Tf 340 ${y} Td (${amount}) Tj ET\n`
    }).join("")
  const watermark = "/Artifact << /Type /Pagination /Subtype /Watermark >> BDC\n" +
    "q 0.85 g BT /F1 72 Tf 0.707 0.707 -0.707 0.707 170 590 Tm (DRAFT) Tj ET Q\nEMC\n"

  // 별도 Form XObject에 문구를 넣고 페이지에서 회전·확대·투명도를 지정한 경우.
  const form = "BT /F1 24 Tf (DRAFT) Tj ET\n"
  function placeForm(matrix: string) {
    return `/Artifact << /Subtype /Watermark /Type /Pagination >> BDC\nq ${matrix} cm /Fade gs /Mark Do Q\nEMC\n`
  }

  async function read(stream: string, mark = "", annotation = "") {
    const doc = await parsePdfDocument(buildSyntheticPdf(stream, mark, annotation), { ocr: false })
    assert.ok(!doc.warnings?.some(w => w.code === "OCR_APPLIED" || w.code === "PARTIAL_PARSE"))
    return doc
  }

  async function verify(stream: string, mark = "", label = "DRAFT", annotation = "") {
    const doc = await read(stream, mark, annotation)
    assert.ok(doc.markdown.includes("DRAFT bulletin"), doc.markdown)
    const tables = doc.blocks.filter(b => b.type === "table")
    assert.deepEqual(tables.map(b => b.table?.cells.map(row => row.map(cell => cell.text))), [rows])
    const labels = doc.blocks.filter(b => b.type === "paragraph" && b.text === label)
    assert.equal(labels.length, label ? 1 : 0, doc.markdown)
    if (label) assert.equal(doc.blocks[0], labels[0])
  }

  it("대조본과 그리지 않은 Form은 항목과 금액을 세 행으로 묶는다", async () => {
    await verify(body, "", "")
    await verify(body, form, "")
  })

  it("직접 그린 워터마크와 같은 단어가 제목에 있어도 둘 다 보존한다", async () => {
    await verify(body + watermark)
    await verify(watermark + body)
  })

  it("숫자 워터마크만 남은 쪽에서 같은 숫자의 쪽번호만 거른다", async () => {
    const footer = "BT /F1 10 Tf 290 20 Td (2026) Tj ET\n"
    const doc = await read(watermark.replace("DRAFT", "2026") + footer)
    assert.equal(doc.markdown, "2026")
    assert.deepEqual(doc.pages?.map(p => p.markdown), ["2026"])
  })

  for (const [position, matrix] of [
    ["오른쪽 위 모서리", "0.354 -0.354 0.354 0.354 520 770"],
    ["왼쪽 여백 세로", "0 1 -1 0 28 520"],
    ["표 위 대각선", "2.12 2.12 -2.12 2.12 170 590"],
  ]) {
    it(`${position}의 반투명 Form은 행·셀을 바꾸지 않는다`, async () => {
      await verify(body + placeForm(matrix), form)
    })
  }

  it("세로 표시 문구는 회전한 글자 영역 전체를 덮은 경우에만 숨긴다", async () => {
    const mark = "/Artifact /WM BDC BT /F1 20 Tf 0 1 -1 0 58 400 Tm (DRAFT) Tj ET EMC\n"
    // 기준선 오른편 흰 배경은 세로 글자를 덮지 않는다. 왼편까지 덮으면 감춘다.
    await verify(mark + "q 1 g 58 390 200 120 re f Q\n" + body)
    const hidden = await read(mark + "q 1 g 30 390 200 120 re f Q\n" + body)
    assert.equal(hidden.markdown, (await read(body)).markdown)
  })

  it("이름으로 참조한 속성과 중첩된 내용도 EMC까지만 분리한다", async () => {
    const mark = "/Artifact /WM BDC\n/Span BMC\n" + placeForm("2 2 -2 2 170 590") + "EMC EMC\n"
    await verify(mark + body, form)
    await verify(body + "/Artifact /WM BDC\n" + form + "EMC\n")
  })

  it("행 사이에 끼운 표식도 콘텐츠 순서와 무관하게 같은 표를 낸다", async () => {
    const lines = body.split("\n")
    for (const at of [1, 2, 4, 6]) {
      const input = lines.slice()
      input.splice(at, 0, placeForm("1.4 -1.4 1.4 1.4 240 640"))
      await verify(input.join("\n"), form)
    }
  })

  it("폼 내부에서 닫지 않은 표식이 폼 뒤의 본문까지 묶지 않는다", async () => {
    const input = "q 1 0 0 1 100 740 cm /Mark Do Q\n" + body
    const a = await read(input, "/Artifact /WM BDC\n" + form)
    const b = await read(input, form)
    assert.equal(a.markdown, b.markdown)
  })

  it("Watermark 주석의 보이는 모양을 본문과 분리한다", async () => {
    await verify(body, form, "DRAFT", "Watermark")
  })

  it("일반 Artifact, 다른 태그의 Subtype, 닫히지 않은 표식은 본문 그대로 읽는다", async () => {
    for (const stream of ["/Artifact BMC\n" + body + "EMC", "/Span /WM BDC\n" + body + "EMC", "/Artifact /WM BDC\n" + body]) {
      await verify(stream, "", "")
    }
  })

  it("회전한 논문 식별 도장만 분리하고 일반 글꼴·가로 인용은 그대로 둔다", async () => {
    const label = "arXiv:2401.12345v2 [cs.CL]"
    const stamp = (font: string, matrix: string) => `BT /${font} 20 Tf ${matrix} Tm (${label}) Tj ET\n`
    for (const matrix of ["0 1 -1 0 32 237", "0.707 0.707 -0.707 0.707 155 230"]) {
      await verify(body + stamp("arXivStAmP", matrix), "", label)
    }
    for (const extra of [stamp("arXivStAmP", "1 0 0 1 50 72"), stamp("F1", "0 1 -1 0 32 237")]) {
      const doc = await read(body + extra)
      assert.ok(doc.markdown.includes(label))
      assert.notEqual(doc.blocks[0].text, label)
    }
  })
})
