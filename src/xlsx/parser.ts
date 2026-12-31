/**
 * XLSX (Office Open XML Spreadsheet) 파서
 *
 * ZIP + XML 구조를 jszip + XML 파서(src/xml/dom)로 파싱하여 IRBlock[]로 변환.
 * 각 시트 → heading(시트명) + table(데이터) 블록.
 */

import type JSZip from "jszip"
import { DOMParser, warnInto } from "../xml/dom.js"
import type {
  IRBlock, IRTable, IRCell, DocumentMetadata, InternalParseResult,
  ParseOptions, ParseWarning, ExtractedImage, MemoNote, SheetCell,
} from "../types.js"
import { KordocError, precheckZipSize, unzipLimitBytes, stripDtd } from "../utils.js"
import { blocksToMarkdown, escapeLiteralDollar, MAX_TABLE_CELLS, newTableCellBudget, SPARSE_GRID_RATIO } from "../table/builder.js"
import { escapeLiteralTags, tidyScriptTags, wrapScript, type ScriptKind } from "../script-tags.js"
import { MAX_SHEET_COLS, MAX_SHEET_ROWS, MAX_SHEET_TEXT, clipSheetMerge, selectSheets, sheetToBlocks, type SheetMerge, type SheetTextBudget } from "./sheet-blocks.js"
import { readZipEntry } from "../hwpx/parser-shared.js"
import { readRels, resolvePart, sheetDrawingItems, sheetPartReads } from "./sheet-charts.js"
import { XlsxImages } from "./sheet-pictures.js"
import { sheetComments } from "./sheet-comments.js"
import { applySheetLinks, hyperlinkFormula, MAX_RANGE_CHARS, type SheetLink } from "./sheet-links.js"
import { SheetCells } from "./sheet-cells.js"
import { FormulaGroups } from "./formula-groups.js"
import { addXmlCell, type SourceCell } from "./xml-cell.js"
import { decodeXstring } from "./xstring.js"
import { NS_REL, NS_REL_STRICT, selectAlternates, sheetChildren, sheetElements, styleItems } from "./markup.js"
import { locateMemoBlocks } from "../memo-notes.js"
import { hasPercent, numericSections, numericSectionText, percentDecimals, percentText, pickSection, type PercentDigits } from "./percent-format.js"
import { nameTable } from "../shared/name-table.js"
import { applyCoreProperties } from "../shared/core-props.js"
import { openOoxml } from "../shared/ooxml-package.js"
import { invisibleLog, reportInvisible } from "../invisible-text.js"
import {
  hiddenTexts, hidingStyles, invisibleCells, markCell, MAX_RICH_STRINGS, mayHide, noteSheetInvisible, readHidingStyles, readSheetHides, runProperties, sheetHides, tablePaint, textRuns,
  type HidingStyles, type SheetHides, type TextRun,
} from "./invisible.js"
export { percentDecimals, percentText, type PercentDigits }

// ─── 상수 ────────────────────────────────────────────

/** ZIP 압축 해제 누적 최대 크기 (100MB) — ZIP bomb 방지 */
const MAX_DECOMPRESS_SIZE = unzipLimitBytes(100 * 1024 * 1024)
const MAX_XLSX_ENTRIES = 500

/** 외부 참조마다 붙는 관계 파일 한 개만 본체와 묶어 센다. openOoxml 이 만든 별칭은 원래 ZIP 이름으로 가린다. */
function pairedExternalLinkRels(zip: JSZip): number {
  let pairs = 0
  for (const path of Object.keys(zip.files)) {
    const match = /^xl\/externalLinks\/_rels\/(externalLink[1-9]\d*\.xml)\.rels$/.exec(path)
    if (!match || zip.file(path)?.unsafeOriginalName !== path) continue
    const part = `xl/externalLinks/${match[1]}`
    if (zip.file(part)?.unsafeOriginalName === part) pairs++
  }
  return pairs
}

// ─── 숫자값 정리 ──────────────────────────────────────

/** 부동소수점 아티팩트 정리 (132.30000000000001 → 132.3, 지수 표기 7.0000000000000007E-2 → 0.07). 숫자 칸에만 쓴다 */
function cleanNumericValue(raw: string): string {
  if (!/^-?\d+(?:\.\d+|(?:\.\d+)?E[+-]?\d+)$/i.test(raw)) return raw
  const num = parseFloat(raw)
  if (!isFinite(num)) return raw
  // 정수는 정리할 꼬리가 없다. 15자리로 자르면 큰 수의 끝자리를 잃는다 (XLS 경로와 같은 규칙)
  if (Number.isInteger(num)) return num.toString()
  // toPrecision(15)로 IEEE 754 오차 제거 후 불필요한 후행 0 제거
  const cleaned = parseFloat(num.toPrecision(15)).toString()
  return cleaned
}

// ─── 셀 참조 파싱 ──────────────────────────────────────

/** "A1" → { col: 0, row: 0 }, "AB123" → { col: 27, row: 122 } */
function parseCellRef(ref: string): { col: number; row: number } | null {
  const m = ref.match(/^([A-Z]+)(\d+)$/)
  if (!m) return null
  let col = 0
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64)
  return { col: col - 1, row: parseInt(m[2], 10) - 1 }
}

function parseMergeRef(ref: string): SheetMerge | null {
  const parts = ref.split(":")
  if (parts.length > 2) return null
  const start = parseCellRef(parts[0])
  const end = parts.length === 1 ? start : parseCellRef(parts[1])
  if (!start || !end) return null
  return { r1: start.row, c1: start.col, r2: end.row, c2: end.col }
}

// ─── XML 헬퍼 ──────────────────────────────────────────

function getElements(parent: Element, tagName: string): Element[] {
  // 같은 파트에서 기본 이름과 접두사가 섞여도 같은 네임스페이스의 요소를 문서 순서대로 읽는다.
  return Array.from(parent.getElementsByTagNameNS(parent.namespaceURI, tagName))
}

/** 칸 글 → IR 글: 엑셀 이스케이프(_x000D_)를 풀고, 리터럴 $ 는 \$, "<sub>" 는 \<sub> (#122) */
function cellText(raw: string): string {
  return escapeLiteralTags(escapeLiteralDollar(decodeXstring(raw)))
}

type RichText = string | { text: string; raw: string }

function richText(text: string, raw?: string): RichText {
  return raw === undefined || text === raw ? text : { text, raw }
}

type ScriptSpan = { start: number; end: number; kind: ScriptKind }

/** _xHHHH_ 는 t 별로 풀지만 원문 태그는 여러 t 에 걸칠 수 있다. 글 전체를 이스케이프한 뒤 실제 첨자만 감싼다. */
function richCellText(text: string, scripts: ScriptSpan[]): string {
  const escaped = escapeLiteralTags(text)
  if (!scripts.length) return escapeLiteralDollar(escaped)
  let i = 0, added = 0
  const offset = (end: number) => {
    if (escaped.length !== text.length) {
      for (; i < end; i++) if (text[i] !== escaped[i + added]) added++
    }
    return end + added
  }
  let out = "", prev = 0
  for (const span of scripts) {
    const start = offset(span.start), end = offset(span.end)
    out += escaped.slice(prev, start) + wrapScript(escaped.slice(start, end), span.kind)
    prev = end
  }
  return tidyScriptTags(escapeLiteralDollar(out + escaped.slice(prev)))
}

function parseXml(text: string, warnings?: ParseWarning[], part = ""): Document {
  const doc = new DOMParser(warnInto(warnings, `XLSX ${part}`)).parseFromString(stripDtd(text), "text/xml") as unknown as Document
  if (text.includes("AlternateContent")) selectAlternates(doc.documentElement)
  return doc
}

// ─── 공유 문자열 파싱 ──────────────────────────────────

const NAMED: Record<string, string> = nameTable({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" })
const TAG_RE: Record<string, RegExp> = {}

/** xml 에서 이름이 name 인 요소(접두사 무관)마다 [여는 태그 시작, 안쪽 시작, 안쪽 끝, 닫는 태그 끝]. 자기 닫는 요소는 안쪽이 빈 구간.
 *  같은 이름이 겹치거나 닫히지 않거나 짝 없는 닫는 태그가 있으면 null (DOM 으로).
 *  여는 태그마다 정규식 [\s\S]*? 로 닫는 태그를 찾으면, 닫히지 않는 여는 태그(이름이 si 로 시작하는 si.a 포함)마다 끝까지 훑어
 *  제곱 시간이었다(6KB XLSX, 12만 개 64.8초). 태그를 한 번만 앞에서 뒤로 짝짓는다 */
function elementSpans(xml: string, name: string): Array<[number, number, number, number]> | null {
  const re = (TAG_RE[name] ??= new RegExp(`<(/?)(?:[\\w.-]+:)?${name}(?=[\\s/>])[^>]*?(/?)>`, "g"))
  re.lastIndex = 0
  const out: Array<[number, number, number, number]> = []
  let start = -1, body = -1
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    const end = m.index + m[0].length
    if (m[1]) {
      if (body < 0) return null
      out.push([start, body, m.index, end])
      start = body = -1
    } else if (body >= 0) return null
    else if (m[2]) out.push([m.index, end, end, end])
    else { start = m.index; body = end }
  }
  return body >= 0 ? null : out
}

/** 공유 문자열의 흔한 꼴(si 안 t·r·rPh, 기본 엔티티)은 DOM 없이 읽는다: 묶음 DOM 으로도 82MB(300만 항목)에 RSS 2GB 를 썼다.
 *  CDATA·주석·DTD·모르는 엔티티·짝이 맞지 않는 태그가 있으면 null (DOM 으로). 규칙은 collectRichText 와 같다: rPh(후리가나) 글은 빼고 t 글을 잇는다 */
function sharedStringsFast(xml: string, keepRaw: boolean): RichText[] | null {
  if (/<!\[CDATA\[|<!--|<!DOCTYPE|<!ENTITY/.test(xml)) return null
  const out: RichText[] = []
  const sis = elementSpans(xml, "si")
  if (!sis) return null
  for (const [, from, to] of sis) {
    let body = xml.slice(from, to)
    const rph = elementSpans(body, "rPh")
    if (!rph) return null
    if (rph.length) {
      let kept = "", at = 0
      for (const [s, , , e] of rph) { kept += body.slice(at, s); at = e }
      body = kept + body.slice(at)
    }
    // 위·아래첨자 run 이 있으면 run 마다 글을 따로 풀어 감싼다(run 밖 t 는 평문)
    const pieces: Array<[string, ScriptKind | null]> = []
    if (SCRIPT_RUN_HINT.test(body)) {
      const rs = elementSpans(body, "r")
      if (!rs) return null
      let at = 0
      for (const [s, a, b, e] of rs) {
        pieces.push([body.slice(at, s), null])
        const run = body.slice(a, b)
        pieces.push([run, runScriptKind(run)])
        at = e
      }
      pieces.push([body.slice(at), null])
    } else pieces.push([body, null])
    let cell = "", source = ""
    const scripts: ScriptSpan[] = []
    for (const [part, kind] of pieces) {
      const ts = elementSpans(part, "t")
      if (!ts) return null
      let text = ""
      for (const [, a, b] of ts) {
        const raw = part.slice(a, b)
        // 글 안에 태그·엔티티 아닌 & 가 있으면 DOM 으로 (깨진 XML 은 DOM 이 경고를 낸다)
        if (raw.includes("<") || /&(?!(?:#\d+|#x[0-9a-fA-F]+|\w+);)/.test(raw)) return null
        let bad = false
        const decoded = raw.replace(/\r\n?/g, "\n").replace(/&(?:#(\d+)|#x([0-9a-fA-F]+)|(\w+));/g, (all, dec, hex, name) => {
          if (dec || hex) { const cp = parseInt(dec ?? hex, dec ? 10 : 16); if (cp > 0 && cp <= 0x10ffff) return String.fromCodePoint(cp) }
          else if (NAMED[name]) return NAMED[name]
          bad = true
          return all
        })
        if (bad) return null
        // _xHHHH_ 는 한 t 안에서만 이스케이프다.
        text += decodeXstring(decoded)
        if (keepRaw) source += decodeXstring(decoded, true)
      }
      if (kind) scripts.push({ start: cell.length, end: cell.length + text.length, kind })
      cell += text
    }
    out.push(richText(richCellText(cell, scripts), keepRaw ? source : undefined))
  }
  return out
}

/** run 서식(rPr)의 위·아래첨자: ECMA-376 §18.4.14 vertAlign(ST_VerticalAlignRun superscript·subscript·baseline) */
const SCRIPT_RUN_HINT = /<(?:[\w.-]+:)?vertAlign\b/
const VERT_ALIGN_RE = /<(?:[\w.-]+:)?vertAlign\b[^>]*?\bval\s*=\s*["'](superscript|subscript)["']/

/** run 안 rPr 의 vertAlign → 첨자 종류. rPr 밖(t 글)의 같은 꼴은 보지 않는다 */
function runScriptKind(run: string): ScriptKind | null {
  const rPr = elementSpans(run, "rPr")
  if (!rPr?.length) return null
  const m = VERT_ALIGN_RE.exec(run.slice(rPr[0][1], rPr[0][2]))
  return m ? (m[1] === "superscript" ? "sup" : "sub") : null
}

/** DOM run 의 rPr > vertAlign → 첨자 종류 */
function runScriptKindOf(r: Element): ScriptKind | null {
  const props = runProperties(r)
  if (!props) return null
  const alignment = sheetChildren(props, "vertAlign")[0]
  const val = alignment?.getAttribute("val")
  return val === "superscript" ? "sup" : val === "subscript" ? "sub" : null
}

/** si/is 하위 t 텍스트 수집 — rPh(후리가나) 하위 t는 본문이 아니므로 제외 */
function collectRichText(root: Element, keepRaw: boolean): RichText {
  let out = "", source = ""
  function append(text: string) {
    out += decodeXstring(text)
    if (keepRaw) source += decodeXstring(text, true)
  }
  const scripts: ScriptSpan[] = []
  let fallback: Element | undefined
  let kind: ScriptKind | null
  // 재귀 대신 스택으로(차례는 같다): si 안 8,000겹이 호출 스택을 넘겨 문서 전체가 실패했다
  const children = sheetElements(root)
  const stack = [{ parent: root, children, i: 0 }]
  while (stack.length) {
    const top = stack[stack.length - 1]
    if (top.i >= top.children.length) { stack.pop(); continue }
    const el = top.children[top.i++]
    const local = el.localName
    if (local === "rPh") continue
    // 같은 접두사를 물려받은 조각마다 루트까지 거슬러 올라가지 않는다.
    const inherited = el.parentNode === top.parent && el.prefix === top.parent.prefix && !el.hasAttribute(el.prefix ? `xmlns:${el.prefix}` : "xmlns")
    if (!inherited && el.namespaceURI !== root.namespaceURI) {
      // 본문 대신 다른 네임스페이스의 t 하나만 바로 넣은 파일도 읽는다.
      if (local === "t" && top.parent === root) fallback = el
      continue
    }
    if (local === "t") append(el.textContent ?? "")
    else if (local === "r" && (kind = runScriptKindOf(el))) {
      // 첨자 run 은 그 run 이 바로 품은 t 글만 감싼다(§18.4.4 run = rPr + t). 첨자가 아닌 run 은 종전처럼 안으로 내려간다
      const start = out.length
      for (const c of sheetChildren(el, "t")) append(c.textContent ?? "")
      scripts.push({ start, end: out.length, kind })
    } else stack.push({ parent: el, children: sheetElements(el), i: 0 })
  }
  if (fallback && children.length === 1) append(fallback.textContent ?? "")
  return richText(richCellText(out, scripts), keepRaw ? source : undefined)
}

/** 빠른 길은 요소의 접두사를 구별하지 않으므로 루트와 같은 접두사만 쓰고 안에서 다시 선언하지 않을 때만 쓴다. */
function uniformSstNamespace(body: string, prefix: string): boolean {
  if (/\sxmlns(?::|\s*=)/.test(body)) return false
  if (!prefix) return !/<[^\s<>/:]+:/.test(body)
  for (let i = body.indexOf("<"); i >= 0; i = body.indexOf("<", i + 1)) {
    if (body[i + 1] !== "/" && !body.startsWith(prefix, i + 1)) return false
  }
  return true
}

/** 공유 문자열: 통째로 DOM 을 만들면 82MB(300만 항목)에 RSS 3.6GB 를 썼다. 시트처럼 </si> 경계에서 잘라 묶음마다 DOM 을 만들고 버린다
 *  (루트 여는 태그를 다시 씌워 네임스페이스는 같다). CDATA·주석이 있으면 경계 문자열이 글로 끼어들 수 있어 통째로 */
function parseSharedStrings(xml: string, hiding: HidingStyles, keepRaw: boolean, warnings?: ParseWarning[]): RichText[] {
  if (!xml) return []
  const root = /<([\w.-]+:)?sst\b[^>]*>/.exec(xml)
  if (root && uniformSstNamespace(xml.slice(root.index + root[0].length), root[1] ?? "")) {
    const fast = sharedStringsFast(xml, keepRaw)
    if (fast) {
      hiding.runs = sharedTextRuns(xml, hiding)
      return fast
    }
  }
  const strings: RichText[] = []
  const take = (part: string) => {
    const doc = parseXml(part, warnings, "xl/sharedStrings.xml")
    // <si><t>text</t></si> 또는 <si><r><t>text</t></r>...</si>
    for (const si of sheetChildren(doc.documentElement, "si")) {
      if (hiding.runs.size < MAX_RICH_STRINGS) {
        const runs = textRuns(si, hiding.palette, cellText)
        if (runs) hiding.runs.set(strings.length, runs)
      }
      strings.push(collectRichText(si, keepRaw))
    }
  }
  if (!root || xml.includes("<![CDATA[") || xml.includes("<!--")) { take(xml); return strings }
  const close = `</${root[1] ?? ""}sst>`
  const end = xml.lastIndexOf(close)
  if (end < 0) { take(xml); return strings }
  const body = xml.slice(root.index + root[0].length, end)
  for (const chunk of xmlChunks(body, /<\/(?:[\w.-]+:)?si>/g)) take(root[0] + chunk + close)
  return strings
}

/**
 * 제 글꼴이 있는 조각이 든 공유 문자열 → 조각들(보이지 않는 글 찾기, invisible.ts). 안 보이는 글꼴이 든 문자열만 모은다: 칸 서식에 안 보이는
 * 글꼴이 있으면 보이는 조각도 가려야 하니 조각이 든 문자열을 다 모은다. 문자열 수백만 개를 다시 읽지 않게 그 자리만 DOM 으로 세운다
 */
function sharedTextRuns(xml: string, hiding: HidingStyles): Map<number, TextRun[]> {
  const runs = new Map<number, TextRun[]>()
  const root = /<([\w.-]+:)?sst\b[^>]*>/.exec(xml)
  if (!root || !/<(?:[\w.-]+:)?rPr\b/.test(xml) || /<!\[CDATA\[|<!--/.test(xml)) return runs
  const every = [...hiding.xfs.values()].some(x => x.font)
  const fonts = elementSpans(xml, "rPr")?.filter(([, from, to]) => every || mayHide(xml.slice(from, to))) ?? []
  const items = fonts.length ? elementSpans(xml, "si") : null
  if (!items) return runs
  let part = "", picked: number[] = []
  const take = () => {
    const doc = parseXml(`${root[0]}${part}</${root[1] ?? ""}sst>`)
    sheetChildren(doc.documentElement, "si").forEach((si, n) => {
      const pieces = textRuns(si, hiding.palette, cellText)
      if (pieces) runs.set(picked[n], pieces)
    })
    part = ""
    picked = []
  }
  let at = 0
  for (const [from] of fonts) {
    while (at < items.length && items[at][3] <= from) at++
    if (at >= items.length || runs.size + picked.length >= MAX_RICH_STRINGS) break
    if (items[at][0] > from || picked[picked.length - 1] === at) continue
    part += xml.slice(items[at][0], items[at][3])
    picked.push(at)
    if (part.length >= CHUNK_CHARS) take()
  }
  if (picked.length) take()
  return runs
}

// ─── 날짜 서식 판정 ────────────────────────────────────

/**
 * 날짜 서식 셀의 종류: "elapsed" 는 [h]:mm:ss 처럼 24시간을 넘겨 세는 경과 시간(날짜가 아니라 길이).
 * "elapsed:<자리 수>" 는 소수 초까지 센다. "time:<서식>" 은 연·일 없이 시각을 적은 서식으로 월·요일이 함께 올 수 있다.
 * "weekday:<서식>" 은 한국어 요일만 든 서식(aaa "월"·aaaa "월요일")
 */
export type DateKind = "date" | "datetime" | "elapsed" | `elapsed:${number}` | `time:${string}` | `weekday:${string}`

/** ECMA-376 내장 날짜 numFmtId (14~17: 날짜, 18~22·45·47: 시각 포함, 46: 경과 시간 [h]:mm:ss).
 *  27~36·50~58 은 동아시아 판 내장 서식(로캘마다 모양이 다르다, §18.8.30) — 한국어판 표를 따른다: 32·33 은 시각
 *  (h"시" mm"분"), 나머지는 날짜(31 = yyyy"년" mm"월" dd"일" 등). styles.xml 에 numFmt 정의 없이 번호만 쓰여 종전엔
 *  시리얼 숫자로 나왔다 (인사혁신처 고시 명단 시트의 고시일 "42734" = 2016년 12월 30일, formats xlsx 3건) */
const BUILTIN_DATE_FMT: ReadonlyMap<number, DateKind> = new Map<number, DateKind>([
  [14, "date"], [15, "date"], [16, "date"], [17, "date"],
  // 시각만 든 내장 서식은 그 서식 문자열로(ECMA-376 §18.8.30, 32·33 은 한국어판)
  [18, "time:h:mm AM/PM"], [19, "time:h:mm:ss AM/PM"], [20, "time:h:mm"], [21, "time:h:mm:ss"], [22, "datetime"],
  [45, "time:mm:ss"], [46, "elapsed"], [47, "time:mm:ss.0"],
  ...[27, 28, 29, 30, 31, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58].map(id => [id, "date"] as [number, DateKind]),
  [32, `time:h"시" mm"분"`], [33, `time:h"시" mm"분" ss"초"`],
])

/**
 * 커스텀 formatCode의 날짜 패턴 감지.
 * 따옴표 리터럴·[조건/색상]·\이스케이프를 제거한 뒤 y/m/d/h/s가 있으면 날짜,
 * 그중 h/s가 있으면 시간 포함(datetime)으로 분류. 날짜 아니면 null.
 * [h]·[mm]·[ss] 는 24시간을 넘겨 세는 경과 시간이라 elapsed — 대괄호를 지우기 전에 본다.
 * aaa·aaaa 만 있으면 요일(근무표에서 날짜 칸을 한 번 더 참조해 "월" 로 보인다). 종전엔 날짜로 보지 않아 일련번호 46370 이 나왔다.
 * y·d 없이 h/s 만 있으면 시각만 든 서식이라 "time:<서식>"(종전엔 datetime 이라 "1899-12-31T09:30:00" 처럼 기준일이 붙었다).
 */
export function classifyDateFormat(code: string): DateKind | null {
  const visible = code.replace(/"[^"]*"|[\\_*]./g, " ")
  if (/\[(?:h+|m+|s+)\]/i.test(visible)) {
    const fraction = /(?:s|\[s+\])\.(0+)/i.exec(visible)
    return fraction ? `elapsed:${fraction[1].length}` : "elapsed"
  }
  const stripped = visible.replace(/\[[^\]]*\]/g, "")
  if (!/[ymdhs]/i.test(stripped)) return /a{3}/i.test(stripped) ? `weekday:${code}` : null
  if (!/[hs]/i.test(stripped)) return "date"
  // AM/PM·A/P 의 a·p·m 은 서식 글자가 아니다
  return /[yd]/i.test(stripped.replace(/AM\/PM|A\/P/gi, "")) ? "datetime" : `time:${code}`
}

/**
 * 연·일 없는 시각 서식에서 h·hh(시), m·mm(월 또는 분), s·ss(초), 초 뒤 .0·.00(소수 초), aaa·aaaa(요일),
 * AM/PM(오전/오후, [$-409] 같은 다른 로캘이면 AM/PM)·A/P, 따옴표 글·역슬래시 글자는 그대로, [색·로캘]·_x·*x 는 뺀다.
 */
function formatDateTime(serial: number, section: string, date1904: boolean, calendar = false): string | null {
  // 로캘 표지가 없거나 한국어([$-412])·시스템([$-F400]) 이면 오전/오후, 다른 로캘([$-409] 등)이면 AM/PM
  const loc = /\[\$[^-\]]*-([^\]]*)\]/.exec(section)?.[1]?.toLowerCase()
  const english = loc !== undefined && !/^(?:0*412|f400|f800|x-sys\w*)$/.test(loc) && !(calendar && /^(?:ko|ko-kr)$/.test(loc))
  type Tok = { t: "y" | "d" | "h" | "m" | "s" | "month" | "weekday" | "frac" | "ampm" | "ap" | "lit"; n: number; v?: string }
  const toks: Tok[] = []
  for (let i = 0; i < section.length;) {
    const c = section[i]
    const run = (ch: string): number => { let k = i; while (k < section.length && section[k].toLowerCase() === ch) k++; return k - i }
    if (c === '"') { const end = section.indexOf('"', i + 1); const e = end < 0 ? section.length : end; toks.push({ t: "lit", n: 0, v: section.slice(i + 1, e) }); i = e + 1 }
    else if (c === "\\") { toks.push({ t: "lit", n: 0, v: section[i + 1] ?? "" }); i += 2 }
    else if (c === "[") { const end = section.indexOf("]", i); i = end < 0 ? section.length : end + 1 }
    else if (c === "_" || c === "*") i += 2
    else if (/^AM\/PM/i.test(section.slice(i, i + 5))) { toks.push({ t: "ampm", n: 0 }); i += 5 }
    else if (/^A\/P/i.test(section.slice(i, i + 3))) { toks.push({ t: "ap", n: 0, v: section[i] }); i += 3 }
    else if (/^aaa/i.test(section.slice(i, i + 3))) { const n = section[i + 3]?.toLowerCase() === "a" ? 4 : 3; toks.push({ t: "weekday", n }); i += n }
    else if (calendar && /[yd]/i.test(c)) { const n = run(c.toLowerCase()); toks.push({ t: c.toLowerCase() as "y" | "d", n }); i += n }
    else if (/[hms]/i.test(c)) { const n = run(c.toLowerCase()); toks.push({ t: c.toLowerCase() as "h" | "m" | "s", n }); i += n }
    else if (c === "." && section[i + 1] === "0" && toks.some(x => x.t === "s")) { let k = i + 1; while (section[k] === "0") k++; toks.push({ t: "frac", n: k - i - 1 }); i = k }
    else { toks.push({ t: "lit", n: 0, v: c }); i++ }
  }
  // 글자를 건너뛰고 시 바로 뒤 또는 초 바로 앞의 m·mm 만 분이다. mm"월" h:mm 의 두 mm 는 서로 다르다.
  const fields = toks.filter(x => x.t !== "lit")
  fields.forEach((x, i) => {
    if (x.t === "m" && (x.n > 2 || (fields[i - 1]?.t !== "h" && fields[i + 1]?.t !== "s"))) x.t = "month"
  })
  const digits = Math.min(3, toks.find(x => x.t === "frac")?.n ?? 0)
  const unit = 10 ** digits
  const day = 86400 * unit
  let date = Math.floor(serial)
  let units = Math.round((serial - date) * day)
  if (units >= day) {
    units -= day
    if (!calendar || fields.some(x => x.t === "h" || x.t === "s")) date++
  }
  const sec = Math.floor(units / unit), sub = units % unit
  const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = sec % 60
  const twelve = toks.some(x => x.t === "ampm" || x.t === "ap")
  const pad = (v: number, n: number): string => (n >= 2 ? String(v).padStart(2, "0") : String(v))
  let iso: string | null = null
  let out = ""
  for (const x of toks) {
    if (x.t === "h") out += pad(twelve ? h % 12 || 12 : h, x.n)
    else if (x.t === "m") out += pad(m, x.n)
    else if (x.t === "y" || x.t === "month" || x.t === "d") {
      // 1900 체계의 0일은 ISO 날짜로는 1899-12-31이지만 표시 서식에서는 1900년 1월 0일로 센다.
      iso ??= !date1904 && date === 0 ? "1900-01-00" : calendarIso(date, date1904, "date")
      if (!iso) return null
      if (x.t === "y") out += iso.slice(x.n <= 2 ? 2 : 0, 4)
      else if (x.t === "month") out += pad(Number(iso.slice(5, 7)), x.n)
      else if (x.n >= 3) out += weekday(date, date1904, x.n)
      else out += pad(Number(iso.slice(8)), x.n)
    } else if (x.t === "weekday") out += weekday(date, date1904, x.n)
    else if (x.t === "s") out += pad(s, x.n)
    else if (x.t === "frac") out += "." + String(sub).padStart(digits, "0").slice(0, x.n).padEnd(x.n, "0")
    else if (x.t === "ampm") out += english ? (h < 12 ? "AM" : "PM") : (h < 12 ? "오전" : "오후")
    else if (x.t === "ap") out += x.v === "a" ? (h < 12 ? "a" : "p") : (h < 12 ? "A" : "P")
    else out += x.v
  }
  return out.trim()
}

// 엑셀 요일은 시리얼을 7로 나눈 나머지(1 = 일요일)
function weekday(serial: number, date1904: boolean, width: number): string {
  const day = "토일월화수목금"[Math.floor(serial + (date1904 ? 1462 : 0)) % 7]
  return day + (width > 3 ? "요일" : "")
}

/** 내장/커스텀 numFmtId → 날짜 종류 (날짜 아니면 null) */
export function dateKindOfFmt(fmtId: number, customFormats: Map<number, string>): DateKind | null {
  const builtin = BUILTIN_DATE_FMT.get(fmtId)
  if (builtin) return builtin
  const code = customFormats.get(fmtId)
  return code !== undefined ? classifyDateFormat(code) : null
}

/**
 * Excel 날짜 시리얼 → ISO 문자열 (date1904 반영).
 * 1900 체계는 존재하지 않는 1900-02-29(시리얼 60) 이전 구간 보정.
 * 범위 밖(음수·year>9999)이면 null → 호출자가 원시값 유지.
 */
export function dateSerialToIso(serial: number, date1904: boolean, kind: DateKind): string | null {
  if (!isFinite(serial) || serial < 0) return null
  if (kind.startsWith("time:")) return formatDateTime(serial, kind.slice(5), date1904)
  // 경과 시간은 날짜가 아니라 길이 — 기준일을 붙이지 않고 24시간을 넘겨 센다(1.5 → 36:00:00, 근무 시간 합계 등)
  if (kind === "elapsed" || kind.startsWith("elapsed:")) {
    const places = kind === "elapsed" ? 0 : Number(kind.slice(8))
    const digits = Math.min(3, places)
    const unit = 10 ** digits
    const units = Math.round(serial * 86400 * unit)
    const total = Math.floor(units / unit)
    const hh = Math.floor(total / 3600)
    const mm = Math.floor((total % 3600) / 60)
    const ss = total % 60
    const fraction = places ? "." + String(units % unit).padStart(digits, "0").padEnd(places, "0") : ""
    return `${String(hh).padStart(2, "0")}:${String(mm).padStart(2, "0")}:${String(ss).padStart(2, "0")}${fraction}`
  }
  if (kind.startsWith("weekday:")) {
    return kind.slice(8).replace(/"([^"]*)"|\\(.)|\[[^\]]*\]|[_*].|a{3,4}/gi,
      (m, quoted?: string, escaped?: string) => quoted ?? escaped ?? (/^a/i.test(m) ? weekday(serial, date1904, m.length) : "")).trim()
  }
  return calendarIso(serial, date1904, kind)
}

function calendarIso(serial: number, date1904: boolean, kind: DateKind): string | null {
  // 1900 체계 시리얼 60 은 엑셀이 있다고 치는 1900-02-29 다(엑셀 화면도 그렇게 보인다). Date 로는 만들 수 없어 글로 짓는다.
  // 종전엔 59 와 같은 1900-02-28 로 나왔다(XLS·XLSX 공통)
  if (!date1904 && serial >= 60) {
    const inDay = Math.round((serial - 60) * 86400000)
    if (inDay < 86400000) return kind === "datetime" ? `1900-02-29T${new Date(inDay).toISOString().slice(11, 19)}` : "1900-02-29"
  }
  let days = serial
  if (date1904) days += 1462
  else if (days < 60) days += 1
  // 기준일 1899-12-30 — epoch(1970-01-01)의 시리얼은 25569
  const ms = Math.round((days - 25569) * 86400000)
  const d = new Date(ms)
  if (isNaN(d.getTime()) || d.getUTCFullYear() > 9999) return null
  const iso = d.toISOString()
  return kind === "datetime" ? iso.slice(0, 19) : iso.slice(0, 10)
}

/**
 * 자리 채움 숫자 서식("000-0000-0000"·"000000-0000000"·"00000"·"0##-####-####") 한 구역 → 칸 모양(자리 0·# 과 글자). 자리와 구분 글자
 * (줄표·빈칸·괄호, 따옴표·역슬래시로 적은 글자, 폭 맞춤 "_x" 는 빈칸, 채움 "*x" 는 없음)만 든 구역만. 엑셀에 01023456789 를 치면
 * 숫자 1023456789 와 이 서식으로 저장돼, 원시값만 읽으면 앞 0 과 줄표가 빠진 번호가 나왔다(전화·주민번호 가리기가 못 찾음).
 * 따옴표·이스케이프 밖 점은 소수점, 쉼표는 천 단위, 빗금은 분수라 받지 않는다. hash 가 false 면 # 자리가 든 구역도 받지 않는다.
 * 자리 글자의 뜻은 ECMA-376 Part 1 §18.8.31: 0 은 숫자가 없으면 0, # 은 비움
 */
export function digitPattern(code: string, hash = false): string | null {
  if (!code || code.includes(";")) return null
  const literal = (s: string) => s.replace(/0/g, "\u0000").replace(/#/g, "\u0001") // 글자로 적은 0·# 은 자리가 아니다
  let out = ""
  let zeros = 0
  for (let i = 0; i < code.length; i++) {
    const c = code[i]
    if (c === "0" || (hash && c === "#")) { out += c; zeros++ }
    else if (c === "\\" && i + 1 < code.length) out += literal(code[++i])
    else if (c === '"') {
      const end = code.indexOf('"', i + 1)
      if (end < 0) return null
      out += literal(code.slice(i + 1, end))
      i = end
    } else if (hash && (c === "_" || c === "*") && i + 1 < code.length) { out += c === "_" ? " " : ""; i++ }
    else if ("- ()".includes(c)) out += c
    else return null
  }
  return zeros >= 4 ? out : null
}

/** 정수 값을 자리 채움 모양에 오른쪽부터 채운다. 자리보다 길거나 정수가 아니면 null */
export function fillDigits(raw: string, pattern: string): string | null {
  if (!/^\d+$/.test(raw)) return null
  const slots = (pattern.match(/[0#]/g) ?? []).length
  if (raw.length > slots) return null
  let k = raw.length - slots
  return pattern.replace(/[0#]/g, c => raw[k++] ?? (c === "0" ? "0" : "")).replace(/\u0000/g, "0").replace(/\u0001/g, "#")
}

/**
 * 값의 숫자가 모자라 구분 글자 사이의 # 자리 묶음이 통째로 비는가. 오른쪽부터 채우므로 묶음은 제 오른쪽 자리 수보다 숫자가 많아야 차고, 0 자리가
 * 든 묶음은 늘 찬다. "0##-####-####" 칸의 0(빈 칸을 가리킨 수식의 값)이 "0--0", 내선 1234 가 "0--1234" 로 나왔다: 번호 꼴이 아니니 원시값으로 둔다
 */
function hasEmptyGroup(digits: number, pattern: string): boolean {
  let right = 0
  for (const group of pattern.split(/[^0#]+/).reverse()) {
    if (group && !group.includes("0") && digits <= right) return true
    right += group.length
  }
  return false
}

function sectionDigitPattern(body: string): string | null {
  for (let m; (m = /^\[([^\]]*)\]/.exec(body)); body = body.slice(m[0].length)) {
    if (/^(?:<=|>=|<>|<|>|=)\s*-?\d+(?:\.\d+)?$/.test(m[1]) || /^\$-[0-9A-Fa-f]+$/.test(m[1])) continue
    if (/^[hms]+$/i.test(m[1]) || !/^(?:[A-Za-z]+|[가-힣]+)\s?\d*$/.test(m[1])) return null
  }
  return digitPattern(body, true)
}

/**
 * 자리 채움 숫자 서식 → 값을 칸 글로 바꾸는 함수(못 채우면 null 을 돌려 원시값을 쓴다). 엑셀이 구역을 고르는 규칙(ECMA-376 Part 1 §18.8.31)대로:
 * 날짜·백분율과 같은 규칙으로 구역을 고른다. 숫자 구역이 셋이면 조건 없는 둘째 구역은 음수용이다.
 * 값은 음이 아닌 정수만 받으므로 음수 구역은 쓰이지 않는다.
 * # 자리가 든 구역("0##-####-####")은 숫자가 모자라면 자리를 비운다. 그래서 줄표·빗금으로 시작하게 되는 짧은 값은 음수·분수로 읽히니 원시값으로 두고,
 * 가운데 묶음이 통째로 비는 값(0 → "0--0")도 원시값으로 둔다(hasEmptyGroup).
 * 종전엔 한 구역 서식에서 # 자리를 받지 않아 "0##-####-####" 칸의 01012345678 이 1012345678 로 나왔다.
 * 조건 없는 서식은 맨 앞 자리가 0 인 것만 받는다(앞자리 0 을 채워 원시값에 없는 숫자가 생기는 번호 서식). 맨 앞이 # 인 서식
 * ("# ##0" 빈칸 천 단위·"####-##-##"·"###-##-#####")은 원시값에 숫자가 다 있고 구분 글자만 더하는 것이라 종전대로 원시값을 낸다:
 * 숫자 칸은 값 그대로 내는 것이 기본 계약이고(formats 게이트 xlsxNumRecall), 이것까지 바꾸면 통계표의 수가 "6 117 784" 로 나온다
 */
export type DigitFormat = (raw: string) => string | null
export function digitFormat(code: string): DigitFormat | null {
  const sections = numericSections(code).map(s => ({ ...s, pattern: sectionDigitPattern(s.code) }))
  const conditional = sections.some(s => s.cond)
  // 값이 갈 구역 가운데 채울 수 있는 것이 하나도 없으면 숫자 자리 서식이 아니다
  if (!sections.some((s, i) => s.pattern && (conditional || i === 0 || i === 2))) return null
  if (!conditional && !sections[0].pattern) return null
  if (!conditional && sections.some((s, i) => (i === 0 || i === 2) && s.pattern && /^[^0#]*#/.test(s.pattern))) return null
  return raw => {
    if (!/^\d+$/.test(raw)) return null
    const pattern = pickSection(Number(raw), sections)?.section.pattern
    if (!pattern) return null
    const text = fillDigits(raw, pattern)
    if (text === null || !pattern.includes("#")) return text
    if (hasEmptyGroup(raw.length, pattern)) return null
    const shown = text.trim()
    return shown && !/^[-/]/.test(shown) ? shown : null
  }
}

export type NumberFormat = (raw: string, cleaned?: string) => string | null

// ECMA-376 §18.8.30. 통화 기호가 로캘에 따라 달라지는 내장 서식은 기호를 추측하지 않는다.
const BUILTIN_DISPLAY = new Map<number, string>([
  [1, "0"], [2, "0.00"], [3, "#,##0"], [4, "#,##0.00"], [9, "0%"], [10, "0.00%"],
  [11, "0.00E+00"], [31, 'yyyy"년" mm"월" dd"일"'],
  [37, "#,##0;(#,##0)"], [38, "#,##0;(#,##0)"], [39, "#,##0.00;(#,##0.00)"], [40, "#,##0.00;(#,##0.00)"],
  [48, "##0.0E+0"],
])

// 지수 앞 정수 자리가 0이면 과학 표기, ##0이면 지수가 3의 배수인 공학 표기다.
// 리터럴은 한 자리로 가려 앞뒤 글만 살린다. 따옴표 안의 E나 중간에 글이 낀 꼴은 지수로 읽지 않는다.
function scientificFormat({ tokens }: ReturnType<typeof numericSections>[number]) {
  const mask = tokens.map(t => t.lit ? "_" : t.s).join("")
  const match = /^([_(+ -]*)(0|##0)(?:\.(0+#*))?E([+-])(0{1,3})([_) -]*)$/.exec(mask)
  if (!match) return null
  const [, before, integer, fraction = "", plus, exponent, after] = match
  if (fraction.length > 14 || before.includes("(") !== after.includes(")")) return null
  const prefix = tokens.slice(0, before.length).map(t => t.s).join("")
  const suffix = tokens.slice(tokens.length - after.length).map(t => t.s).join("")
  let formatter: Intl.NumberFormat | undefined
  return (n: number, sign: boolean) => {
    formatter ??= new Intl.NumberFormat("en-US", {
      notation: integer === "0" ? "scientific" : "engineering",
      minimumFractionDigits: fraction.replace(/#+$/, "").length, maximumFractionDigits: fraction.length,
    })
    const [mantissa, power] = formatter.format(Number(Math.abs(n).toPrecision(15))).split("E")
    const expSign = power.startsWith("-") ? "-" : plus === "+" ? "+" : ""
    const digits = power.replace(/^-/, "").padStart(exponent.length, "0")
    return (n < 0 && sign ? "-" : "") + (prefix + mantissa + "E" + expSign + digits + suffix).trim()
  }
}

export function displayNumberFormat(code: string, date1904: boolean): NumberFormat | null {
  if (!code || code.length > 255) return null
  const sections = numericSections(code, true).map(section => {
    const kind = classifyDateFormat(section.code)
    const visible = section.tokens.filter(t => !t.lit).map(t => t.s).join("")
    const scientific = !kind && visible.includes("E") ? scientificFormat(section) : null
    const supported = kind
      ? !/[a-z0-9#?%]/i.test(visible.replace(/AM\/PM|A\/P|a{3,4}|s{1,2}(?:\.0+)?|h{1,2}|m{1,2}|d{1,4}|y{1,4}/gi, "")) && !/m{3}/i.test(visible)
      : !/[a-z1-9/]|\..*\./i.test(visible) && (/[0#?]/.test(visible) || /["\\]/.test(section.code) || visible.trim() === "-")
    const pattern = kind || scientific ? null : sectionDigitPattern(section.code)
    return { ...section, kind, scientific, supported: supported || !!scientific, pattern }
  })
  if (!sections.some(s => s.supported)) return null
  return raw => {
    const n = Number(raw)
    if (!Number.isFinite(n) || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(raw.trim())) return null
    const picked = pickSection(n, sections)
    if (!picked?.section.supported) return null
    const { section, sign } = picked
    let text: string | null
    if (section.kind) {
      if (n < 0) return null
      text = section.kind.startsWith("elapsed") ? dateSerialToIso(n, date1904, section.kind)
        : formatDateTime(n, section.code, date1904, true)
    } else {
      if (Number.isInteger(n) && Math.abs(n) >= 1e15) return null
      const pattern = section.pattern
      if (pattern?.includes("#") && Number.isInteger(n) && hasEmptyGroup(String(Math.abs(n)).length, pattern)) return null
      text = section.scientific ? section.scientific(n, sign) : numericSectionText(n, section, sign)
    }
    return text ? escapeLiteralTags(escapeLiteralDollar(text)) : null
  }
}

export function numberFormat(id: number, custom: Map<number, string>, date1904: boolean, options?: ParseOptions): NumberFormat | null {
  const code = custom.get(id)
  if (options?.xlsxFormat) {
    const display = code ?? BUILTIN_DISPLAY.get(id)
    if (display !== undefined) return displayNumberFormat(display, date1904)
  }
  const percent = options?.xlsxPercent === true
  const kind = dateKindOfFmt(id, custom)
  if (!kind) {
    const pct = percent && percentDecimals(id, custom)
    const digits = code ? digitFormat(code) : null
    if (pct) return (raw, cleaned = raw) => percentText(raw, pct) ?? digits?.(cleaned) ?? null
    return digits && ((raw, cleaned = raw) => digits(cleaned))
  }
  if (!code || BUILTIN_DATE_FMT.has(id) || !/;|\[[<>=]/.test(code)) return raw => dateSerialToIso(parseFloat(raw), date1904, kind)
  const formats = numericSections(code).map(section => {
    const kind = classifyDateFormat(section.code)
    return { ...section, kind, percent: percent && hasPercent(section), digits: kind ? null : digitFormat(section.code) }
  })
  if (!formats.length) return null
  return (raw, cleaned = raw) => {
    const n = Number(raw)
    if (!raw.trim() || !Number.isFinite(n)) return null
    const pick = pickSection(n, formats)
    if (!pick) return null
    const { section, sign } = pick
    if (section.kind) return dateSerialToIso(n, date1904, section.kind)
    if (section.percent) return numericSectionText(n, section, sign)
    return section.digits?.(cleaned) ?? null
  }
}

interface SheetStyles {
  display: Map<number, NumberFormat>
  implicit?: NumberFormat
  originals?: Map<number, NonNullable<SheetCell["numberFormat"]>>
}

function unsignedId(value: string): number {
  return /^\d+$/.test(value) && +value <= 0xffffffff ? +value : -1
}

function parseStyleXfs(xml: string, date1904: boolean, options: ParseOptions | undefined, hiding: HidingStyles, warnings: ParseWarning[]): SheetStyles {
  const doc = parseXml(xml, warnings, "xl/styles.xml")
  readHidingStyles(doc, hiding)
  const customFormats = new Map<number, string>()
  const codes = options?.sheetCells ? new Map<number, string>() : undefined
  for (const el of styleItems(doc, "numFmts", "numFmt")) {
    const attr = el.getAttribute("numFmtId") ?? ""
    const id = parseInt(attr, 10)
    if (isNaN(id)) continue
    const code = el.getAttribute("formatCode") ?? ""
    customFormats.set(id, code)
    if (codes && id >= 0 && unsignedId(attr) === id && code) codes.set(id, decodeXstring(code, true))
  }
  const formats = new Map<number, NumberFormat>()
  const originals: SheetStyles["originals"] = codes ? new Map() : undefined
  const xfs = styleItems(doc, "cellXfs", "xf")
  for (let i = 0; i < xfs.length; i++) {
    const attr = xfs[i].getAttribute("numFmtId") ?? ""
    const fmtId = parseInt(attr, 10)
    if (isNaN(fmtId)) continue
    const disabled = /^(?:0|false)$/.test(xfs[i].getAttribute("applyNumberFormat") ?? "")
    if (originals && !disabled && fmtId >= 0 && unsignedId(attr) === fmtId) {
      const code = codes?.get(fmtId)
      originals.set(i, code ? { id: fmtId, code } : { id: fmtId })
    }
    if (options?.xlsxFormat && disabled) continue
    const format = numberFormat(fmtId, customFormats, date1904, options)
    if (format) formats.set(i, format)
  }
  return { display: formats, implicit: options?.xlsxFormat ? formats.get(0) : undefined, originals }
}

// ─── 시트 목록 파싱 ─────────────────────────────────────

interface SheetInfo {
  name: string
  sheetId: string
  rId: string
  hidden: boolean
}

function parseWorkbook(xml: string, warnings?: ParseWarning[]): { sheets: SheetInfo[]; date1904: boolean } {
  const doc = parseXml(xml, warnings, "xl/workbook.xml")
  const sheets: SheetInfo[] = []
  for (const el of getElements(doc.documentElement, "sheet")) {
    sheets.push({
      name: decodeXstring(el.getAttribute("name") ?? `Sheet${sheets.length + 1}`),
      sheetId: el.getAttribute("sheetId") ?? "",
      rId: el.getAttributeNS(NS_REL, "id") ?? el.getAttributeNS(NS_REL_STRICT, "id") ?? el.getAttribute("r:id") ?? "",
      hidden: /^(?:veryH|h)idden$/.test(el.getAttribute("state") ?? ""),
    })
  }
  // workbookPr date1904 — 날짜 시리얼 기준 체계
  const prEls = getElements(doc.documentElement, "workbookPr")
  const d1904 = prEls.length > 0 ? prEls[0].getAttribute("date1904") : null
  return { sheets, date1904: d1904 === "1" || d1904 === "true" }
}

/** workbook.xml.rels 파싱 → rId → target 매핑 */
function parseRels(xml: string, warnings?: ParseWarning[]): Map<string, string> {
  const doc = parseXml(xml, warnings, "xl/_rels/workbook.xml.rels")
  const map = new Map<string, string>()
  const rels = getElements(doc.documentElement, "Relationship")
  for (const rel of rels) {
    const id = rel.getAttribute("Id")
    const target = rel.getAttribute("Target")
    if (id && target) map.set(id, target)
  }
  return map
}

// ─── 워크시트 파싱 ──────────────────────────────────────

/** 행 묶음 크기(글자 수) — 시트 XML 을 통째로 DOM 으로 만들면 칸마다 노드가 여럿 남아 5,400만 자 시트(개표 결과 134만 칸)가
 *  RSS 4.4GB 를 먹었다(압축 해제 상한 100MB 시트면 8GB 대). 이만큼 넘은 첫 행 경계에서 잘라 묶음마다 DOM 을 만들고 버린다
 *  (행 폭과 무관하게 묶음 DOM 이 수십 MB 안 — 256K 자로 같은 시트 RSS 4.4GB → 0.7~0.9GB) */
const CHUNK_CHARS = 1 << 18

const CHUNK_TAGS = /<(\/?)(?:[^\s<>/:]+:)?(?:row|si|AlternateContent)(?=[\s/>])[^<>]*?(\/?)>/g

function* xmlChunks(body: string, close: RegExp): Generator<string> {
  if (body.length <= CHUNK_CHARS) { yield body; return }
  const tags = body.includes("AlternateContent") ? CHUNK_TAGS : close
  let start = 0, depth = 0
  for (const m of body.matchAll(tags)) {
    if (m[1] !== undefined && !m[2]) depth += m[1] ? -1 : 1
    const end = m.index + m[0].length
    if (depth || end - start < CHUNK_CHARS) continue
    yield body.slice(start, end)
    start = end
  }
  if (start < body.length) yield body.slice(start)
}

/**
 * 시트 XML 을 행 묶음 문서 문자열로 자른다 — 묶음마다 루트 여는 태그(네임스페이스 선언)와 sheetData 여는 태그를 다시 씌워
 * 행 안 해석(접두어·엔티티)은 통째 파싱과 같다. 마지막 묶음은 sheetData 뒤(병합 목록)를 담은 문서. sheetData 가 없거나
 * 행 경계 문자열이 글로 끼어들 수 있는 CDATA·주석이 sheetData 안에 있으면 통째로 한 묶음
 */
function* sheetXmlChunks(xml: string): Generator<string> {
  const tags = /<!--|<!\[CDATA\[|<((?:[\w.-]+:)?(worksheet|sheetData))(?=[\s/>])[^<>]*?(\/?)>/g
  let root, sd
  for (let m = tags.exec(xml); m; m = tags.exec(xml)) {
    if (!m[1]) {
      const end = xml.indexOf(m[0] === "<!--" ? "-->" : "]]>", tags.lastIndex)
      if (end < 0) break
      tags.lastIndex = end + 3
    } else if (m[2] === "worksheet") root ??= m
    else { sd = m; break }
  }
  if (!root || !sd) { yield xml; return }
  const rootClose = `</${root[1]}>`
  // 병합 목록을 담는 마지막 묶음에는 sheetData 앞 부분도 싣는다 — 스키마(CT_Worksheet) 순서상 mergeCells 는 sheetData 뒤지만
  // 앞에 두는 생성기도 있고, 통째 파싱하던 종전 파서는 위치와 무관하게 읽었다
  const head = xml.slice(root.index + root[0].length, sd.index)
  if (head.includes("AlternateContent")) {
    let depth = 0
    for (const m of head.matchAll(CHUNK_TAGS)) if (!m[2]) depth += m[1] ? -1 : 1
    if (depth > 0) { yield xml; return }
  }
  if (sd[3] === "/") { yield root[0] + head + xml.slice(sd.index + sd[0].length); return }
  const bodyStart = sd.index + sd[0].length
  const sdClose = `</${sd[1]}>`
  const bodyEnd = xml.indexOf(sdClose, bodyStart)
  const cdata = xml.indexOf("<![CDATA[", bodyStart), comment = xml.indexOf("<!--", bodyStart)
  if (bodyEnd < 0 || (cdata >= 0 && cdata < bodyEnd) || (comment >= 0 && comment < bodyEnd)) { yield xml; return }
  const wrap = (body: string) => `${root[0]}${sd[0]}${body}${sdClose}${rootClose}`
  for (const chunk of xmlChunks(xml.slice(bodyStart, bodyEnd), /<\/(?:[\w.-]+:)?row>/g)) yield wrap(chunk)
  yield root[0] + head + xml.slice(bodyEnd + sdClose.length)
}

function sourceFormula(cell: SourceCell, f: Element, formula: string, groups: FormulaGroups): void {
  cell.formula = formula.trim() ? formula : true
  const kind = f.getAttribute("t")
  if (kind !== "shared" && kind !== "array") return
  const info: NonNullable<SheetCell["formulaInfo"]> = { kind }
  cell.formulaInfo = info
  const index = unsignedId(f.getAttribute("si") ?? "")
  if (kind === "shared" && index >= 0) info.index = index
  const ref = f.getAttribute("ref")
  const m = ref && /^[A-Z]{1,3}[1-9]\d{0,6}(?::[A-Z]{1,3}[1-9]\d{0,6})?$/.test(ref) ? parseMergeRef(ref) : null
  if (ref && m && m.r1 <= cell.row && cell.row <= m.r2 && m.r2 < MAX_SHEET_ROWS
      && m.c1 <= cell.col && cell.col <= m.c2 && m.c2 < MAX_SHEET_COLS) info.ref = ref
  groups.record(cell, m, ref !== null)
}

/** 워크시트 XML → 행별 칸 글(희소, 행 번호 → 열별 글) + 병합. 표로 펼치는 건 sheet-blocks. 글을 안 보이게 하는 것은 hides 에 모은다 */
async function parseWorksheet(
  xml: string,
  loadStrings: () => Promise<RichText[]>,
  styles: SheetStyles,
  warnings: ParseWarning[] | undefined,
  part: string | undefined,
  hiding: HidingStyles,
  hides: SheetHides,
  pageNumber: number,
  collector?: SheetCells,
) {
  let sharedStrings: RichText[] | undefined
  const rows = new Map<number, string[]>()
  const errors: NonNullable<ParseWarning["sharedStringErrors"]> = []
  const lost = { count: 0, row: MAX_SHEET_ROWS, errors }
  const links: SheetLink[] = [] // HYPERLINK 수식 칸의 주소
  const sharedLinks = new Map<number, { range: SheetMerge; target: string; label?: string }>()
  const formulas = collector && !collector.full ? new FormulaGroups() : undefined
  const firstCell = collector?.cells.length ?? 0
  let sharedChars = MAX_RANGE_CHARS
  let maxCol = -1
  let prevRow = -1 // 직전 행 번호 — r 부재 행의 순차 유도용 (ECMA-376: r은 optional)
  let lastChunkRoot: Element | undefined

  // 공유 수식은 첫 칸에만 식을 쓴다. 같은 시트·si·ref 안에서만 상수 주소와 결과가 없을 때 쓸 상수 글을 이어받는다.
  function formulaLink(f: Element, formula: string, pos: { row: number; col: number }, cached?: string): ReturnType<typeof hyperlinkFormula> {
    const link = hyperlinkFormula(formula)
    if (f.getAttribute("t") !== "shared") return link
    const si = f.getAttribute("si") ?? ""
    if (unsignedId(si) < 0) return link
    if (formula) {
      sharedLinks.delete(+si)
      const range = parseMergeRef(f.getAttribute("ref") ?? "")
      if (link && range && range.r1 === pos.row && range.c1 === pos.col
        && range.r2 < MAX_SHEET_ROWS && range.c2 < MAX_SHEET_COLS) {
        sharedLinks.set(+si, { range, ...link })
      }
      return link
    }
    const shared = sharedLinks.get(+si)
    if (!shared || f.hasAttribute("ref")) return null
    const { range, target, label } = shared
    const text = cached ?? label
    if (!text || pos.row < range.r1 || pos.row > range.r2 || pos.col < range.c1 || pos.col > range.c2) return null
    sharedChars -= text.length + target.length
    return sharedChars > 0 ? shared : null
  }

  // 데이터 행 파싱 (행 묶음마다)
  for (const chunk of sheetXmlChunks(xml)) {
    lastChunkRoot = parseXml(chunk, warnings, part).documentElement
    const rowEls = getElements(lastChunkRoot, "row")
    for (const rowEl of rowEls) {
      const rAttr = rowEl.getAttribute("r")
      const rowNum = rAttr !== null ? parseInt(rAttr, 10) - 1 : prevRow + 1
      if (rowNum < 0 || rowNum >= MAX_SHEET_ROWS) continue
      if (Number.isFinite(rowNum)) prevRow = rowNum
      if (/^(?:1|true)$/.test(rowEl.getAttribute("hidden") ?? "")) hides.rows.add(rowNum)

      const cells = getElements(rowEl, "c")
      let prevCol = -1 // 직전 셀 열 — r 부재 셀의 순차 유도용
      for (const cellEl of cells) {
        const ref = cellEl.getAttribute("r")
        const pos = ref !== null ? parseCellRef(ref) : { col: prevCol + 1, row: rowNum }
        // row도 col처럼 상한 검증 — "A5000000000" 하나로 그리드 폭주 방지
        if (!pos || !Number.isFinite(pos.row) || pos.row < 0 || pos.row >= MAX_SHEET_ROWS || pos.col >= MAX_SHEET_COLS) continue
        prevCol = pos.col

        // 값 추출
        const type = cellEl.getAttribute("t")
        const vElements = getElements(cellEl, "v")
        const fElements = getElements(cellEl, "f")
        const sAttr = cellEl.getAttribute("s")
        const target = collector?.full ? undefined : collector
        let value = "", runs: TextRun[] | undefined
        let source: string | undefined

        if (vElements.length > 0) {
          source = vElements[0].textContent ?? ""
          const raw = source.trim()
          if (type === "s") {
            sharedStrings ??= await loadStrings()
            const idx = unsignedId(raw)
            const shared = sharedStrings[idx]
            source = typeof shared === "string" ? shared : shared?.raw
            value = typeof shared === "string" ? shared : shared?.text ?? ""
            runs = hiding.runs.get(idx)
            if (shared === undefined) {
              lost.count++
              lost.row = Math.min(lost.row, pos.row + 1)
              if (lost.count <= 8) {
                const row = pos.row + 1, col = pos.col + 1
                errors.push(idx < 0
                  ? { row, col, reason: raw ? "invalid" : "empty" }
                  : { row, col, reason: "unresolved", index: idx })
              }
            }
          } else if (type === "b") {
            value = raw === "1" ? "TRUE" : "FALSE"
          } else if (type === "str") {
            // 수식 결과 글도 공유 문자열·XLS 와 같은 글이다(종전엔 원문 그대로라 "$10 ~ $20" 이 수식으로 읽혔다)
            value = cellText(raw)
            if (target) source = decodeXstring(source, true)
          } else {
            value = raw
            if (type === null || type === "n") {
              // 숫자값 부동소수점 아티팩트 정리 (9895607.8000000007 → 9895607.8). 수식 결과 문자열(t="str")의 "1E5"·"1.50" 은 글자라 그대로
              value = cleanNumericValue(raw)
              const format = sAttr === null ? styles.implicit : styles.display.get(parseInt(sAttr, 10))
              value = format?.(raw, value) ?? value
            }
          }
        } else if (type === "inlineStr") {
          // <is><t>text</t></is>
          const isEl = getElements(cellEl, "is")
          if (isEl.length > 0) {
            const inline = collectRichText(isEl[0], !!target)
            source = typeof inline === "string" ? inline : inline.raw
            value = typeof inline === "string" ? inline : inline.text
            runs = textRuns(isEl[0], hiding.palette, cellText)
          }
        }

        // 계산한 적 없는 수식만 수식으로 보인다. t="str" 의 빈 값은 =IF(B3="","",…) 가 낸 빈칸이다(종전엔 빈칸 자리에 수식 글이 나갔다).
        // t 없는 <v></v> 는 값을 저장하지 않는 프로그램이 쓴 꼴이라 수식, t="str" 이어도 <v> 가 아예 없으면 결과가 없어 수식이다.
        // 공유 수식은 둘째 칸부터 <f/> 에 글이 없다("=" 하나만 나갔다)
        const computed = value !== "" || (type === "str" && vElements.length > 0)
        const expression = fElements[0]?.textContent ?? ""
        if (target) {
          const cell: SourceCell = { pageNumber, row: pos.row, col: pos.col }
          const format = styles.originals?.get(sAttr === null ? 0 : unsignedId(sAttr))
          if (format) cell.numberFormat = format
          if (fElements.length && formulas) sourceFormula(cell, fElements[0], expression, formulas)
          addXmlCell(target, cell, type ?? "n", source)
        }
        const formula = expression.trim()
        const link = fElements.length ? formulaLink(fElements[0], formula, pos, computed ? value : undefined) : null
        const uncomputed = !computed && (formula !== "" || link?.label !== undefined)
        // HYPERLINK 의 결과는 둘째 인자 그대로라 상수면 계산한 적이 없어도 화면 글을 안다
        if (uncomputed) value = link?.label !== undefined ? cellText(link.label) : `=${cellText(formula)}`
        // 수식 글을 낸 칸은 주소가 글에 보이니 두지 않는다. "#시트!A1" 은 이 문서 안 위치라 바깥 주소가 아니다
        if (link && !(uncomputed && link.label === undefined) && !link.target.startsWith("#")) links.push({ row: pos.row, col: pos.col, target: link.target })

        // 행은 희소(Map), 행 안도 희소 — 열 끝(XFD)까지 받으니 앞 빈 칸을 채우면 먼 칸 하나가 1만 6천 칸을 깐다
        let row = rows.get(pos.row)
        if (!row) rows.set(pos.row, (row = []))
        row[pos.col] = value
        const look = hiding.xfs.get(+(sAttr ?? 0))
        if (value && (look || runs)) markCell(hides, pos.row, pos.col, look, type === "b" || type === "e" ? "other" : type === null || type === "n" || type === "d" ? "number" : "text", runs)

        if (pos.col > maxCol) maxCol = pos.col
      }
    }
  }

  if (collector) formulas?.expand(collector, firstCell)
  if (lastChunkRoot) readSheetHides(lastChunkRoot, hiding.dxfs, hides)

  // 병합 셀 파싱
  const merges: SheetMerge[] = []
  const mergeCellElements = lastChunkRoot ? getElements(lastChunkRoot, "mergeCell") : []
  for (const el of mergeCellElements) {
    const ref = el.getAttribute("ref")
    if (!ref) continue
    const m = parseMergeRef(ref)
    if (m) merges.push(clipSheetMerge(m))
  }

  return { rows, merges, maxCol, links, lost, root: lastChunkRoot }
}

/** 시트의 표 서식(xl/tables/tableN.xml)이 칠하는 범위들 */
async function tablePaints(zip: JSZip, sheetPath: string): Promise<SheetMerge[]> {
  const parts = new Set((await readRels(zip, sheetPath)).filter(r => r.type.endsWith("/table")).map(r => resolvePart(sheetPath, r.target)))
  const out: SheetMerge[] = []
  for (const part of parts) {
    const file = zip.file(part)
    if (file) out.push(...tablePaint(parseXml(await readZipEntry(file, "xml")).documentElement))
  }
  return out
}

// ─── 메인 파서 ─────────────────────────────────────────

/** sheetText 는 바깥 문서의 시트 글자·표 칸 예산: 다른 문서에 끼운 통합 문서로 읽을 때 그 남은 양을 함께 쓴다(없으면 통합 문서마다 새 예산) */
export async function parseXlsxDocument(
  buffer: ArrayBuffer,
  options?: ParseOptions,
  sheetText?: SheetTextBudget,
  render = blocksToMarkdown,
): Promise<InternalParseResult> {
  // 비압축 크기는 관계 파일까지 모두 센다. 모든 파트에 짝이 있어도 엔트리는 상한의 두 배까지다.
  const { entryCount } = precheckZipSize(buffer, MAX_DECOMPRESS_SIZE, MAX_XLSX_ENTRIES * 2)

  const warnings: ParseWarning[] = []
  const zip = await openOoxml(buffer, "xlsx", warnings)
  if (entryCount > MAX_XLSX_ENTRIES) {
    const count = entryCount - pairedExternalLinkRels(zip)
    if (count > MAX_XLSX_ENTRIES) throw new KordocError(`ZIP 엔트리 수 초과: ${count} (최대 ${MAX_XLSX_ENTRIES})`)
  }

  // XLSX 구조 검증
  const workbookFile = zip.file("xl/workbook.xml")
  if (!workbookFile) {
    throw new KordocError("유효하지 않은 XLSX 파일: xl/workbook.xml이 없습니다")
  }

  // 1. 시트 목록 로드
  const { sheets, date1904 } = parseWorkbook(await readZipEntry(workbookFile, "xml"), warnings)
  if (sheets.length === 0) {
    throw new KordocError("XLSX 파일에 시트가 없습니다")
  }

  const collector = options?.sheetCells ? new SheetCells(warnings) : undefined
  let styles: SheetStyles = { display: new Map() }
  const hiding = hidingStyles()
  const stylesFile = zip.file("xl/styles.xml")
  if (stylesFile) {
    try {
      styles = parseStyleXfs(await readZipEntry(stylesFile, "xml"), date1904, options, hiding, warnings)
    } catch {
      // 날짜 판정 실패해도 파싱은 계속 — 대신 날짜 셀이 시리얼 숫자로 노출됨을 경고로 남긴다
      warnings.push({
        code: "PARTIAL_PARSE",
        message: "xl/styles.xml 날짜 서식 판정 실패 — 날짜 셀이 시리얼 숫자로 출력될 수 있습니다",
      })
    }
  }

  // 공유 문자열과 조각 서식을 같은 번호로 읽는다.
  const ssFile = zip.file("xl/sharedStrings.xml")
  let strings: Promise<RichText[]> | undefined
  const loadStrings = () => strings ??= ssFile
    ? readZipEntry(ssFile, "xml").then(xml => parseSharedStrings(xml, hiding, !!collector, warnings))
    : Promise.resolve([])
  if (options?.pages === undefined) await loadStrings()

  // 3. 관계 매핑 (rId → 파일 경로)
  let relsMap = new Map<string, string>()
  const relsFile = zip.file("xl/_rels/workbook.xml.rels")
  if (relsFile) {
    relsMap = parseRels(await readZipEntry(relsFile, "xml"), warnings)
  }
  // 통합 문서가 옮겨졌거나 관계가 일부라도 있으면 번호로 짐작한 파일은 다른 탭의 것일 수 있다.
  const canUseSheetOrder = workbookFile.name.toLowerCase() === "xl/workbook.xml" && relsMap.size === 0 && sheets.every(({ sheetId, rId }, i) =>
    (!sheetId || sheetId === String(i + 1)) && (!rId || rId === `rId${i + 1}`))

  // 4. 페이지 필터
  const { pages, pageCount } = selectSheets(sheets.length, options, warnings)

  // 5. 각 시트 파싱
  const blocks: IRBlock[] = []
  const memos: MemoNote[] = []
  const textBudget: SheetTextBudget = sheetText ?? { left: MAX_SHEET_TEXT }
  const partReads = sheetPartReads()
  // 그림: QR(qrCodes)은 images: false 여도 그림을 읽는다(바이트는 parse() 가 뗀다, DOCX·ODT 와 같다)
  const pictures = new XlsxImages(zip, warnings, options?.images !== false || !!options?.qrCodes)
  // 읽은 시트 파트 → 처음 읽은 시트 이름. 시트 여럿이 같은 파트를 가리키면(관계 Target 이 같다) 같은 표를 시트 수만큼 다시 만들었다(658KB 별칭 30개 31초·1.9GB)
  const readParts = new Map<string, string>()
  const invisible = invisibleLog()
  for (const page of pages) {
    const i = page - 1
    const sheet = sheets[i]
    options?.onProgress?.(page, pageCount)

    // 시트 파일 경로 결정("./"·".." 정규화 + "xl/" 중복 접두어 하위 호환)
    const rawTarget = relsMap.get(sheet.rId)
    if (!rawTarget && !canUseSheetOrder) {
      warnings.push({
        page: i + 1,
        message: `시트 "${sheet.name}"의 관계가 없어 파일을 확인할 수 없습니다`,
        code: "PARTIAL_PARSE",
      })
      continue
    }
    const target = rawTarget ? resolvePart(workbookFile.name, rawTarget) : `xl/worksheets/sheet${i + 1}.xml`
    const sheetFile = zip.file(target) ?? (rawTarget?.startsWith("xl/") ? zip.file(resolvePart("", rawTarget)) : null)
    if (!sheetFile) {
      warnings.push({
        page: i + 1,
        message: `시트 "${sheet.name}" 파일을 찾을 수 없습니다: ${target}`,
        code: "PARTIAL_PARSE",
      })
      continue
    }
    const sheetPath = sheetFile.name
    const first = readParts.get(sheetPath)
    if (first !== undefined) {
      warnings.push({
        page: i + 1,
        message: `시트 "${sheet.name}" 는 앞 시트 "${first}" 와 같은 파일(${sheetPath})을 가리켜 다시 읽지 않았습니다`,
        code: "PARTIAL_PARSE",
      })
      continue
    }
    readParts.set(sheetPath, sheet.name)

    try {
      const sheetXml = await readZipEntry(sheetFile, "xml")
      const hides = sheetHides(sheet.hidden)
      const { rows, merges, maxCol, links, lost, root } = await parseWorksheet(sheetXml, loadStrings, styles, warnings, sheetPath, hiding, hides, i + 1, collector)
      if (lost.count) warnings.push({
        page: i + 1, row: lost.row, sheetIssue: "cell", code: "PARTIAL_PARSE", sharedStringErrors: lost.errors,
        message: `시트 "${sheet.name}": 공유 문자열에 없는 번호를 가리키는 칸 ${lost.count}개의 글을 읽지 못했습니다`,
      })
      if (hides.cells.size) hides.painted.push(...await tablePaints(zip, sheetPath))
      const unseen = invisibleCells(rows, merges, hides)
      if (options?.xlsxLinks !== false) await applySheetLinks(zip, sheetPath, root, rows, links)
      const sheetBlocks = sheetToBlocks(sheet.name, rows, maxCol, merges, i, warnings, options?.keepTrailingEmptyCols, textBudget)
      for (const b of sheetBlocks) blocks.push(b) // 표 칸 예산에 걸린 시트는 칸 글 문단 수십만 개라 펼침 인자로 넘기지 않는다
      const tableBlock = sheetBlocks.find(b => b.type === "table")
      if (sheet.hidden && tableBlock?.table) tableBlock.table.sourceSheetHidden = true
      noteSheetInvisible(invisible, unseen, i + 1, tableBlock)
      // charts 옵션을 켰을 때만. 원본 표 구조 모드(layoutTables "keep")는 내지 않는다 — 표 서수가 시트 표와 어긋난다
      const repeats = partReads.repeats, cut = textBudget.shapeCut ?? 0
      const cells = options?.charts && options.layoutTables !== "keep" ? (textBudget.cells ??= newTableCellBudget()) : undefined
      const refused = cells?.refused ?? 0
      const items = await sheetDrawingItems(zip, sheetPath, partReads, textBudget, {
        pictures: options?.xlsxImages === true, alt: !!options?.imageAlt,
        charts: cells && { page: i + 1, warnings, cells },
      })
      if (cells && cells.refused > refused) {
        warnings.push({ page: i + 1, message: `시트 "${sheet.name}": 차트 ${cells.refused - refused}개는 표 격자가 글 있는 칸의 ${SPARSE_GRID_RATIO}배를 넘거나 통합 문서 표 칸 예산(${MAX_TABLE_CELLS})을 넘어 표 대신 글을 문단으로 냈습니다`, code: "TRUNCATED_TABLE" })
      }
      for (const item of items) {
        if (item.kind === "chart") {
          for (const block of item.blocks) blocks.push(block)
          continue
        }
        if (item.kind === "text") {
          blocks.push({ type: "paragraph", text: item.text, pageNumber: i + 1 })
          if (sheet.hidden) noteSheetInvisible(invisible, hiddenTexts([item.text]), i + 1, blocks[blocks.length - 1])
          continue
        }
        const filename = await pictures.name(item.part, i + 1)
        if (filename) blocks.push({ type: "image", text: filename, pageNumber: i + 1, ...(item.alt ? { alt: item.alt } : {}) })
      }
      // 칸 메모 — 본문 표에는 섞지 않고 결과 memos 로(HWP·HWPX 메모와 같다)
      const brokenMemos = (part: string, err: unknown): void => {
        warnings.push({
          page: i + 1,
          message: `시트 "${sheet.name}": 메모 파트(${part})를 읽지 못해 그 메모가 빠졌을 수 있습니다: ${err instanceof Error ? err.message : "알 수 없는 오류"}`,
          code: "PARTIAL_PARSE",
        })
      }
      for (const m of await sheetComments(zip, sheetPath, rows, partReads, brokenMemos, warnings)) memos.push(m) // 칸 메모 수십만 개도 펼침 인자 스택 넘침 없이
      if (partReads.repeats > repeats) {
        warnings.push({
          page: i + 1,
          message: `시트 "${sheet.name}": 관계 ${partReads.repeats - repeats}개가 앞에서 읽은 도형·메모·차트 파트를 다시 가리켜 다시 읽지 않았습니다`,
          code: "PARTIAL_PARSE",
        })
      }
      if ((textBudget.shapeCut ?? 0) > cut) {
        warnings.push({
          page: i + 1,
          message: `시트 "${sheet.name}": 통합 문서 표 글자 예산(${MAX_SHEET_TEXT.toLocaleString("en-US")}자)을 넘어 도형 글 ${(textBudget.shapeCut ?? 0) - cut}개를 뺐습니다`,
          code: "PARTIAL_PARSE",
        })
      }
    } catch (err) {
      warnings.push({
        page: i + 1,
        message: `시트 "${sheet.name}" 파싱 실패: ${err instanceof Error ? err.message : "알 수 없는 오류"}`,
        code: "PARTIAL_PARSE",
      })
    }
  }

  // 6. 메타데이터 추출
  const metadata: DocumentMetadata = { pageCount }
  const coreFile = zip.file("docProps/core.xml")
  if (coreFile) {
    try {
      const coreXml = await readZipEntry(coreFile, "xml")
      const doc = parseXml(coreXml, warnings, "docProps/core.xml")
      applyCoreProperties(doc, metadata)
    } catch { /* 메타데이터 실패는 무시 */ }
  }

  reportInvisible(invisible, blocks, warnings)
  const markdown = render(blocks, { tableFormat: options?.tableFormat })
  const located = memos.length ? locateMemoBlocks(blocks, memos, warnings) : []

  return {
    markdown, blocks, metadata, warnings: warnings.length > 0 ? warnings : undefined,
    ...(collector ? { sheetCells: collector.cells } : {}),
    ...(pictures.images.length ? { images: pictures.images } : {}),
    ...(located.length ? { memos: located } : {}),
  }
}
