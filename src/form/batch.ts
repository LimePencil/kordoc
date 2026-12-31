/**
 * 명단 일괄 채우기 — 스프레드시트·CSV 명단의 한 줄마다 같은 서식을 채워 사람마다 HWPX 하나씩 만든다(편지 병합).
 * 첫 행은 열 이름(= 서식 칸 이름), 그 아래 행이 한 사람. 빈 칸 값은 넘기지 않아 서식 칸이 비어 남는다.
 * 채우기 자체는 fillHwpx(원본 서식 보존)를 행마다 부른다.
 */

import { parse } from "../parse.js"
import { plainScripts } from "../script-tags.js"
import type { ParseWarning } from "../types.js"
import { KordocError } from "../utils.js"
import { decodeText } from "../shared/input-file.js"
import { fillHwpx, type HwpxFillResult } from "./filler-hwpx.js"
import { SUB, SUP } from "../render/equation-text.js"
import { fillWithUniqueGuard, normalizeLabel, type FillInput } from "./match.js"

export interface Roster {
  /** 열 이름(첫 행) */
  columns: string[]
  /** 한 사람씩 — columns 와 같은 길이 */
  rows: string[][]
  /** 시트명 등 개인정보가 담길 수 있어 원문 경고는 싣지 않는다 */
  warning?: string
}

/** 명단 행 상한 — 한 번에 만드는 파일 수 */
export const MAX_ROSTER_ROWS = 2000

/** CSV(RFC 4180: 큰따옴표 묶음·"" 이스케이프·묶음 안 줄바꿈) → 행 배열. UTF-8 BOM 은 걷는다 */
export function parseCsv(text: string): string[][] {
  const s = text.replace(/^﻿/, "")
  const rows: string[][] = []
  let row: string[] = [], cell = "", quoted = false
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]
    if (quoted) {
      if (ch === '"' && s[i + 1] === '"') { cell += '"'; i++ }
      else if (ch === '"') quoted = false
      else cell += ch
    } else if (ch === '"' && cell === "") quoted = true
    else if (ch === ",") { row.push(cell); cell = "" }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && s[i + 1] === "\n") i++
      row.push(cell); rows.push(row); row = []; cell = ""
    } else cell += ch
  }
  if (cell !== "" || row.length > 0) { row.push(cell); rows.push(row) }
  return rows
}

/** 파서가 넣은 첨자 표지. 앞뒤 글자는 걷었을 때 수가 이어지는지 보려고 읽는다 */
const SCRIPT_TAG = /(?<!\\)<(sup|sub)>([^<\n]*)<\/\1>/g

/**
 * 첨자 표지 → 첨자 문자("10m<sup>2</sup>" → "10m²", "CO<sub>2</sub>" → "CO₂"). 첨자 문자가 없는 글은 태그만 걷고("1<sup>st</sup>" → "1st"),
 * 걷으면 옆의 수와 이어지는 것은 ^ 로 가른다("1,172<sup>50%</sup>" → "1,172^(50%)"). 종전엔 태그가 글자로 찍혔다
 */
function shownScripts(text: string): string {
  return text.replace(SCRIPT_TAG, (tag, kind: string, body: string, at: number) => {
    const map = kind === "sup" ? SUP : SUB
    const chars = [...body.replace(/[−–]/g, "-")].map(c => map[c])
    if (chars.every(Boolean)) return chars.join("")
    const joins = /\d$/.test(text.slice(0, at)) && /^[-−–]?\d/.test(body) || /\d$/.test(body) && /^\d/.test(text.slice(at + tag.length))
    return joins ? plainScripts(tag) : body
  })
}

function unescapeCellText(text: string): string {
  return text.replace(/\\(?=\$|<\/?(?:u|sup|sub)>)/g, "")
}

function checkRosterHeader(warnings: ParseWarning[] | undefined, selectedPage: number, firstRow: number): string | undefined {
  let partial = false
  for (const w of warnings ?? []) {
    if (w.code !== "PARTIAL_PARSE" && w.code !== "TRUNCATED_TABLE") continue
    const affectedPage = w.page ?? 1
    if (affectedPage > selectedPage) continue
    if (affectedPage < selectedPage || firstRow > 0 || w.row === 1) {
      throw new KordocError("명단 첫 행의 열 이름을 확인할 수 없습니다. 첫 행에 열 이름을 적고 다시 저장해 주세요.")
    }
    partial = true
  }
  if (partial) return "명단에서 일부 행이나 값이 빠졌을 수 있습니다. 원본과 결과를 대조하세요."
}

/** CSV 또는 첫 표(2행 이상)를 명단으로 읽는다. rowNumbers 를 주면 빈 행을 거른 뒤의 각 행에 대응하는 원본 행 번호(1부터)를 담는다. */
export async function readRoster(buffer: ArrayBuffer, ext: string, rowNumbers?: number[]): Promise<Roster> {
  let sourceRows: number[] | undefined
  let grid: string[][] | undefined
  let warning: string | undefined
  if (ext.toLowerCase() === ".csv") grid = parseCsv(decodeText(new Uint8Array(buffer)))
  else {
    const r = await parse(buffer, { reflowPages: false, xlsxLinks: false })
    if (!r.success) throw new KordocError(`명단 파일을 읽지 못했습니다: ${r.error}`)
    const block = r.blocks.find(b => b.type === "table" && b.table && b.table.rows >= 2)
    if (block?.table?.sourceSheetHidden) {
      throw new KordocError("명단으로 선택한 표가 숨긴 시트에 있습니다. 사용할 명단을 첫 번째 시트로 옮기고 숨김을 해제해 주세요.")
    }
    sourceRows = block?.table?.sourceRows
    warning = checkRosterHeader(r.warnings, block?.pageNumber ?? 1, sourceRows?.[0] ?? 0)
    grid = block?.table?.cells.map(row => row.map(c => unescapeCellText(shownScripts(c.text))))
  }
  if (!grid || grid.length < 2) throw new KordocError("명단에서 표를 찾지 못했습니다: 첫 행은 열 이름, 그 아래로 한 사람씩 적어 주세요")
  const columns = grid[0].map(c => c.trim())
  const keys = columns.filter(Boolean).map(normalizeLabel)
  if (!keys.length) throw new KordocError("명단 첫 행(열 이름)이 비어 있습니다")
  if (new Set(keys).size < keys.length) throw new KordocError("명단 첫 행의 열 이름이 중복됩니다. 띄어쓰기만 다른 열도 서로 다른 이름으로 바꿔 주세요.")
  const rows: string[][] = []
  for (let i = 1; i < grid.length; i++) {
    const row = columns.map((_, col) => (grid[i][col] ?? "").trim())
    if (row.every(v => v === "")) continue
    rows.push(row)
    rowNumbers?.push((sourceRows?.[i] ?? i) + 1)
  }
  if (rows.length === 0) throw new KordocError("명단에 사람 행이 없습니다")
  if (rows.length > MAX_ROSTER_ROWS) throw new KordocError(`명단이 ${rows.length}행입니다: 한 번에 ${MAX_ROSTER_ROWS}행까지 만듭니다`)
  return { columns, rows, ...(warning ? { warning } : {}) }
}

const BAD_NAME = /[\\/:*?"<>|\u0000-\u001f]/g

/**
 * 행마다 파일 이름(확장자 없음). template 의 {열 이름} 을 그 행 값으로 바꾼다. template 이 없으면 이름 열(성명·이름·성 명)을,
 * 그것도 없으면 첫 열을 쓴다. 쓸 수 없는 글자는 _ 로, 빈 이름은 순번으로, 겹치면 뒤에 _2·_3 을 붙인다
 */
export function rosterFileNames(roster: Roster, template?: string): string[] {
  const keys = roster.columns.map(normalizeLabel)
  const nameCol = keys.findIndex(k => /^(성명|이름|성명한글)$/.test(k))
  const fallback = nameCol >= 0 ? nameCol : 0
  // 대소문자·자모 표기만 다른 이름은 맥·윈도우에서 같은 파일이라 겹친 것으로 본다(뒤 사람 파일이 앞 사람 파일을 덮었다)
  const used = new Set<string>()
  const key = (s: string): string => s.normalize("NFC").toLowerCase()
  return roster.rows.map((row, i) => {
    let name = template !== undefined
      ? template.replace(/\{([^{}]+)\}/g, (m, col: string) => {
        const label = normalizeLabel(col)
        const k = label ? keys.indexOf(label) : -1
        return k >= 0 ? row[k] : m
      })
      : row[fallback]
    name = name.replace(BAD_NAME, "_").replace(/\s+/g, " ").trim().replace(/^\.+/, "").slice(0, 120)
    if (!name) name = String(i + 1).padStart(3, "0")
    let out = name
    for (let n = 2; used.has(key(out)); n++) out = `${name}_${n}`
    used.add(key(out))
    return out
  })
}

export interface BatchRowResult {
  /** 파일 이름(확장자 없음) */
  name: string
  result: HwpxFillResult & { rejected: string[] }
}

/**
 * 명단 한 줄마다 채운 문서를 onRow에 넘긴다. 중복 방지로 거부한 열 이름은 한 번씩만 반환한다.
 */
export async function fillRoster(
  form: ArrayBuffer,
  roster: Roster,
  opts: { formats?: Record<string, string>; fileName?: string; requireUnique?: boolean; signal?: AbortSignal },
  onRow: (row: BatchRowResult, index: number) => Promise<void>,
): Promise<{ rejected: string[] }> {
  const names = rosterFileNames(roster, opts.fileName)
  const formats = new Map(Object.entries(opts.formats ?? {}).map(([key, format]) => [normalizeLabel(key), format]))
  const columnFormats = roster.columns.map(col => formats.get(normalizeLabel(col)))
  const rejected = new Set<string>()
  for (let i = 0; i < roster.rows.length; i++) {
    opts.signal?.throwIfAborted()
    const inputs: Record<string, FillInput> = {}
    roster.columns.forEach((col, k) => {
      const v = roster.rows[i][k]
      if (!col || v === "") return
      const format = columnFormats[k]
      inputs[col] = format ? { value: v, format } : v
    })
    const buffer = form.slice(0)
    const result = opts.requireUnique
      ? await fillWithUniqueGuard(inputs, (values, blocked) => fillHwpx(buffer, values, blocked))
      : { ...(await fillHwpx(buffer, inputs)), rejected: [] }
    for (const label of result.rejected) rejected.add(label)
    await onRow({ name: names[i], result }, i)
  }
  return { rejected: [...rejected] }
}
