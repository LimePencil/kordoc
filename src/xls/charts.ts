/** [MS-XLS] 2.1.7.20.1 Chart Sheet Substream, 2.2.3.2 Chart Data Cache, 2.4.254 SeriesText */
import { escapeLiteralTags } from "../script-tags.js"
import { escapeLiteralDollar } from "../table/builder.js"
import { fmtNum, MAX_CHART_POINTS, MAX_CHART_SERIES } from "../shared/chart-xml.js"
import type { SheetTextBudget } from "../xlsx/sheet-blocks.js"
import { errorCodeToText } from "./cell.js"
import { drawingTexts, keepDrawingText, type DrawingText } from "./notes.js"
import { decodeBof, DT_CHART, OP_BLANK, OP_BOF, OP_BOOLERR, OP_EOF, OP_LABEL, OP_NUMBER, type BiffRecord } from "./record.js"

const OP_SERIES = 0x1003, OP_SERIESTEXT = 0x100d, OP_BEGIN = 0x1033, OP_SERTOCRT = 0x1045, OP_BRAI = 0x1051, OP_SIINDEX = 0x1065

/** SeriesText는 예약어 뒤 ShortXLUnicodeString, Label은 칸 머리 뒤 XLUnicodeString이다. */
function chartString(data: Buffer, short: boolean): string {
  const start = short ? 4 : 9
  if (data.length < start || data[start - 1] > 1) return ""
  const wide = data[start - 1] === 1
  const length = short ? data[2] : data.readUInt16LE(6)
  if (data.length !== start + length * (wide ? 2 : 1)) return ""
  const text = data.toString(wide ? "utf16le" : "latin1", start).replace(/\s+/g, " ").trim()
  return escapeLiteralTags(escapeLiteralDollar(text))
}

function cacheValue(opcode: number, data: Buffer): string {
  if (opcode === OP_LABEL) return chartString(data, false)
  if (opcode === OP_NUMBER) {
    const value = data.length === 14 ? data.readDoubleLE(6) : NaN
    return Number.isFinite(value) ? fmtNum(String(value)) : ""
  }
  if (data.length !== 8) return ""
  if (data[7] === 1) return errorCodeToText(data[6])
  if (data[7] === 0 && data[6] <= 1) return data[6] ? "TRUE" : "FALSE"
  return ""
}

interface Series {
  name?: string
  // SerToCrt가 있는 보통 계열만. 추세선·오차 막대도 Series 번호는 차지한다.
  regular: boolean
  points: Map<number, { label?: string; value?: string; size?: string }>
}

function chartLines(index: number, labels: string[], series: Series[]): string {
  const lines = ["차트 " + index, ...labels]
  for (const [col, s] of series.entries()) {
    if (!s.regular || (!s.points.size && !s.name)) continue
    lines.push("계열 " + (col + 1) + (s.name ? " · " + s.name : ""))
    for (const [row, p] of [...s.points].sort(([a], [b]) => a - b)) {
      lines.push([p.label || (row + 1) + "번", p.value, p.size && "크기 " + p.size].filter(Boolean).join(" · "))
    }
  }
  return lines.length > 1 ? lines.join("\n") : ""
}

function readChart(records: BiffRecord[], start: number, index: number, out: DrawingText[], budget: SheetTextBudget): number {
  const series: Series[] = []
  const labels: string[] = []
  let depth = 0, section = 0, chars = 0, capped = false
  for (let i = start + 1; i < records.length; i++) {
    const { opcode, data } = records[i]
    if (opcode === OP_BOF) {
      if (decodeBof(data)?.dt !== DT_CHART) return i - 1
      depth++
      continue
    }
    if (opcode === OP_EOF) {
      if (depth) { depth--; continue }
      const text = chartLines(index, labels, series)
      if (text && keepDrawingText(text, budget)) out.push({ record: start, text })
      // 독립·내장 차트 모두 자기 BOF 안에 별도 글상자(OBJECTS)가 있다. 바깥 시트는 이 하위 흐름을 건너뛴다.
      for (const item of drawingTexts(records, start, budget)) out.push(item)
      if (capped) budget.shapeCut = (budget.shapeCut ?? 0) + 1
      return i
    }
    if (depth || capped) continue
    if (opcode === OP_SERIES) {
      if (data.length !== 12 || series.length >= MAX_CHART_SERIES) { capped = true; continue }
      series.push({ regular: false, points: new Map() })
    } else if (opcode === OP_SERTOCRT && data.length === 2 && series.length) {
      series[series.length - 1].regular = true
    } else if (opcode === OP_SERIESTEXT) {
      const text = chartString(data, true)
      if (text) {
        chars += text.length + 1
        // Series Begin 4AI의 첫 AI(BRAI id 0)만 계열 이름이다. 축 제목 등은 별도 글로 둔다.
        const prev = records[i - 1]
        if (chars > budget.left || labels.length >= MAX_CHART_POINTS) capped = true
        else if (series.length && prev.opcode === OP_BRAI && prev.data.length >= 8 && prev.data[0] === 0
          && records[i - 2]?.opcode === OP_BEGIN && records[i - 3]?.opcode === OP_SERIES) series[series.length - 1].name = text
        else labels.push(text)
      }
    } else if (opcode === OP_SIINDEX) {
      section = data.length === 2 ? data.readUInt16LE(0) : 0
    } else if (section >= 1 && section <= 3 && (opcode === OP_NUMBER || opcode === OP_LABEL || opcode === OP_BOOLERR)) {
      if (data.length < 6) continue
      const row = data.readUInt16LE(0), s = series[data.readUInt16LE(2)]
      if (!s?.regular) continue
      if (row >= MAX_CHART_POINTS) {
        budget.shapeCut = (budget.shapeCut ?? 0) + 1
        continue
      }
      const text = cacheValue(opcode, data)
      if (!text) continue
      chars += text.length
      if (chars > budget.left) { capped = true; continue }
      const point = s.points.get(row) ?? {}
      if (section === 1) point.value = text
      else if (section === 2) point.label = text
      else point.size = text
      s.points.set(row, point)
    } else if (opcode !== OP_BLANK) section = 0
  }
  return records.length
}

export function sheetChartTexts(records: BiffRecord[], bofIndex: number, budget: SheetTextBudget): DrawingText[] {
  const out: DrawingText[] = []
  if (decodeBof(records[bofIndex].data)?.dt === DT_CHART) {
    readChart(records, bofIndex, 1, out, budget)
  } else {
    let index = 0
    for (let i = bofIndex + 1; i < records.length && records[i].opcode !== OP_EOF; i++) {
      if (records[i].opcode !== OP_BOF) continue
      if (decodeBof(records[i].data)?.dt !== DT_CHART) break
      i = readChart(records, i, ++index, out, budget)
    }
  }
  return out
}
