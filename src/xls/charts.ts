/** [MS-XLS] 2.1.7.20.1 Chart Sheet Substream, 2.2.3.2 Chart Data Cache, 2.4.254 SeriesText */
import { escapeLiteralTags } from "../script-tags.js"
import { escapeLiteralDollar } from "../table/builder.js"
import { fmtNum, MAX_CHART_POINTS, MAX_CHART_SERIES } from "../shared/chart-xml.js"
import type { SheetTextBudget } from "../xlsx/sheet-blocks.js"
import { BIFF8_COLS, errorCodeToText } from "./cell.js"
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

export interface ChartSource {
  name: string
  sheets: ReadonlyMap<number, string>
  value(row: number, col: number): string | undefined
  visits: { left: number }
}

interface Series {
  record: number
  cached: Set<number>
  name?: string
  // SerToCrt가 있는 보통 계열만. 추세선·오차 막대도 Series 번호는 차지한다.
  regular: boolean
  points: Map<number, { label?: string; value?: string; size?: string }>
}

function setPoint(s: Series, row: number, id: number, text: string) {
  const point = s.points.get(row) ?? {}
  if (id === 1) point.value = text
  else if (id === 2) point.label = text
  else point.size = text
  s.points.set(row, point)
}

// [MS-XLS] 2.2.3.2 같은 시트에 자료가 있으면 차트 캐시를 쓰지 않는다.
// Series Begin 4AI에서 직접 가리킨 절대 주소 하나만 읽는다(3.6.6~9 BRAI).
function sheetValues(s: Series, records: BiffRecord[], source: ChartSource, budget: SheetTextBudget, left: number): number {
  let i = s.record + 1
  if (records[i++]?.opcode !== OP_BEGIN) return left
  const series = records[s.record].data
  // BRAI id 순서대로 이름, 값(cValy), 항목(cValx), 크기(cValBSize)
  const counts = [1, series.readUInt16LE(6), series.readUInt16LE(4), series.readUInt16LE(10)]
  for (let id = 0; id < 4; id++) {
    const r = records[i++]
    if (r?.opcode !== OP_BRAI || r.data.length < 8 || r.data[0] !== id) break
    if (records[i]?.opcode === OP_SERIESTEXT) i++
    const d = r.data
    if (d[1] !== 2 || s.cached.has(id) || (!id && s.name)) continue
    const area = d[8] === 0x3b
    if ((!area && d[8] !== 0x3a) || d.length !== (area ? 19 : 15) || d.readUInt16LE(6) !== d.length - 8) continue
    if (source.sheets.get(d.readUInt16LE(9)) !== source.name) continue
    const row = d.readUInt16LE(11), col = d.readUInt16LE(area ? 15 : 13)
    const dr = area ? d.readUInt16LE(13) - row : 0, dc = area ? d.readUInt16LE(17) - col : 0
    if (dr < 0 || dc < 0 || (dr && dc) || col + dc >= BIFF8_COLS) continue
    const count = dr + dc + 1
    if (count !== counts[id] || count > 32767) continue
    // 비어 있는 범위도 방문 수를 센다. 짧은 참조만 반복해 시트 전체를 여러 번 훑지 않는다.
    const take = Math.min(count, MAX_CHART_POINTS, source.visits.left)
    if (take < count) budget.shapeCut = (budget.shapeCut ?? 0) + 1
    source.visits.left -= take
    for (let n = 0; n < take; n++) {
      const cell = source.value(row + (dr ? n : 0), col + (dc ? n : 0))
      if (!cell) continue
      if (cell.length > left) {
        budget.shapeCut = (budget.shapeCut ?? 0) + 1
        return 0
      }
      left -= cell.length
      const text = cell.replace(/\s+/g, " ").trim()
      if (!text) continue
      if (!id) { s.name = text; continue }
      setPoint(s, n, id, text)
    }
  }
  return left
}

function chartLines(index: number, labels: string[], series: Series[], fill: (s: Series) => void): string {
  const lines = ["차트 " + index, ...labels]
  for (const [col, s] of series.entries()) {
    if (!s.regular) continue
    fill(s)
    if (!s.points.size && !s.name) continue
    lines.push("계열 " + (col + 1) + (s.name ? " · " + s.name : ""))
    for (const [row, p] of [...s.points].sort(([a], [b]) => a - b)) {
      lines.push([p.label || (row + 1) + "번", p.value, p.size && "크기 " + p.size].filter(Boolean).join(" · "))
    }
    s.points.clear()
  }
  return lines.length > 1 ? lines.join("\n") : ""
}

function readChart(records: BiffRecord[], start: number, index: number, out: DrawingText[], budget: SheetTextBudget, source?: ChartSource): number {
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
      let left = budget.left - chars
      const text = chartLines(index, labels, series, s => {
        if (source && !capped) left = sheetValues(s, records, source, budget, left)
      })
      if (text && keepDrawingText(text, budget)) out.push({ record: start, text })
      // 독립·내장 차트 모두 자기 BOF 안에 별도 글상자(OBJECTS)가 있다. 바깥 시트는 이 하위 흐름을 건너뛴다.
      for (const item of drawingTexts(records, start, budget)) out.push(item)
      if (capped) budget.shapeCut = (budget.shapeCut ?? 0) + 1
      return i
    }
    if (depth || capped) continue
    if (opcode === OP_SERIES) {
      if (data.length !== 12 || series.length >= MAX_CHART_SERIES) { capped = true; continue }
      series.push({ record: i, cached: new Set(), regular: false, points: new Map() })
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
    } else if (section >= 1 && section <= 3 && (opcode === OP_NUMBER || opcode === OP_LABEL || opcode === OP_BOOLERR || opcode === OP_BLANK)) {
      if (data.length < 6) continue
      const row = data.readUInt16LE(0), s = series[data.readUInt16LE(2)]
      if (!s?.regular) continue
      s.cached.add(section)
      if (opcode === OP_BLANK) continue
      if (row >= MAX_CHART_POINTS) {
        budget.shapeCut = (budget.shapeCut ?? 0) + 1
        continue
      }
      const text = cacheValue(opcode, data)
      if (!text) continue
      chars += text.length
      if (chars > budget.left) { capped = true; continue }
      setPoint(s, row, section, text)
    } else section = 0
  }
  return records.length
}

export function sheetChartTexts(records: BiffRecord[], bofIndex: number, budget: SheetTextBudget, source?: ChartSource): DrawingText[] {
  const out: DrawingText[] = []
  if (decodeBof(records[bofIndex].data)?.dt === DT_CHART) {
    readChart(records, bofIndex, 1, out, budget)
  } else {
    let index = 0
    for (let i = bofIndex + 1; i < records.length && records[i].opcode !== OP_EOF; i++) {
      if (records[i].opcode !== OP_BOF) continue
      if (decodeBof(records[i].data)?.dt !== DT_CHART) break
      i = readChart(records, i, ++index, out, budget, source)
    }
  }
  return out
}
