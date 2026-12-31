import type { SheetCell } from "../types.js"
import { MAX_SHEET_COLS, MAX_SHEET_ROWS, type SheetMerge } from "./sheet-blocks.js"
import type { SheetCells } from "./sheet-cells.js"
import type { SourceCell } from "./xml-cell.js"

type Master = { range: SheetMerge; formula: string }
type SharedMaster = Master & { followers?: SheetCell[] }
type ArrayMaster = Master & { ref: string }

type Axis = { col: number; lower: boolean } | { row: number }
type Template = { parts: (string | Axis)[]; maxRow: number; maxCol: number }

function columnNumber(letters: string): number {
  let col = 0
  for (const c of letters.toUpperCase()) col = col * 26 + c.charCodeAt(0) - 64
  return col
}

function columnName(col: number): string {
  let text = ""
  for (; col; col = Math.floor((col - 1) / 26)) text = String.fromCharCode(65 + (col - 1) % 26) + text
  return text
}

// 시트 접두사는 범위보다 먼저 읽는다. A1:B2!C3 에서 옮길 주소는 C3뿐이다.
const TOKEN = [
  /\s+|"(?:[^"]|"")*"/,
  /'(?:[^']|'')+'!|(?:\[\d+\])?[\p{L}\p{M}\p{N}_.]+(?::[\p{L}\p{M}\p{N}_.]+)?!/u,
  /(?:\$?[a-z]{1,3}\s*:\s*\$?[a-z]{1,3}|\$?\d+\s*:\s*\$?\d+)(?![\p{L}\p{M}\p{N}_.$])/u,
  /(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|[\p{L}\p{M}\p{N}_.$\\]+/u,
  /#(?:N\/A|DIV\/0!|REF!|VALUE!|NAME\?|NULL!|NUM!)|<>|<=|>=|[(){}%,;:*/^&+<=>-]/,
].map(re => re.source).join("|")

/** OOXML 18.17.2.3. 이름의 일부분이나 문자열, 시트 이름은 A1 참조가 아니다.
 *  참조를 구별할 수 없는 문법은 식 전체를 생략한다. */
function template(formula: string): Template | undefined {
  if (formula.length > 8192) return
  const result: Template = { parts: [], maxRow: MAX_SHEET_ROWS, maxCol: MAX_SHEET_COLS }
  let last = 0
  function relative(at: number, text: string, axis: Axis) {
    if (at > last) result.parts.push(formula.slice(last, at))
    result.parts.push(axis)
    last = at + text.length
    if ("col" in axis) result.maxCol = Math.min(result.maxCol, MAX_SHEET_COLS - axis.col)
    else result.maxRow = Math.min(result.maxRow, MAX_SHEET_ROWS - axis.row)
  }
  function reference(at: number, colText: string, rowText: string): boolean {
    const col = columnNumber(colText.replace("$", "")), row = Number(rowText.replace("$", ""))
    if (col > MAX_SHEET_COLS || row > MAX_SHEET_ROWS || (rowText && !row)) return false
    if (col && colText[0] !== "$") relative(at, colText, { col, lower: colText === colText.toLowerCase() })
    if (row && rowText[0] !== "$") relative(at + colText.length, rowText, { row })
    return true
  }

  const token = new RegExp(TOKEN, "iuy")
  const closes: string[] = []
  let needValue = true, previous = ""
  for (let at = 0; at < formula.length;) {
    const word = token.exec(formula)?.[0]
    if (!word) return
    const start = at
    at += word.length
    if (/^\s/.test(word)) continue
    const before = previous
    previous = word
    if (word === "(" || word === "{") {
      closes.push(word === "(" ? ")" : "}")
      needValue = true
    } else if (word === ")" || word === "}") {
      if (closes.pop() !== word || (needValue && before !== "(" && before !== ",")) return
      needValue = false
    } else if (/^[%,;:*/^&+<=>-]/.test(word)) {
      if (needValue && !/^[+,;-]$/.test(word)) return
      if (word === ";" && closes.at(-1) !== "}") return
      needValue = word !== "%"
    } else if (word[0] !== "#" && word.endsWith("!")) {
      needValue = true
    } else {
      if (!needValue && !/\s/.test(formula[start - 1])) return
      needValue = false
      if (/^["#]/.test(word)) continue
      const range = /^(\$?[a-z]{1,3}|\$?\d+)(\s*:\s*)(\$?[a-z]{1,3}|\$?\d+)$/i.exec(word)
      if (range) {
        const columns = /[a-z]/i.test(range[1])
        for (const i of [1, 3]) {
          const pos = i === 1 ? start : at - range[3].length
          if (!reference(pos, columns ? range[i] : "", columns ? "" : range[i])) return
        }
        continue
      }
      if (/^R\d+C\d+$/i.test(word)) return
      const cell = /^(\$?[a-z]{1,3})(\$?\d+)$/i.exec(word)
      // MS-XLSX 2.2.2 structure-reference. 표명[열 이름]은 통째로 유지한다.
      if (formula[at] === "[") {
        if (cell || /^(?:R|C|C\d+R\d+|TRUE|FALSE)$/i.test(word)) return
        if (!/^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*$/u.test(word)) return
        const end = formula.indexOf("]", at + 1)
        if (end < 0 || !/^[\p{L}\p{M}\p{N}_.]+(?: +[\p{L}\p{M}\p{N}_.]+)*$/u.test(formula.slice(at + 1, end))) return
        at = end + 1
        token.lastIndex = at
        continue
      }
      if (cell && formula[at] !== "(" && reference(start, cell[1], cell[2])) continue
      if (word.includes("$")) return
    }
  }
  if (closes.length || needValue) return
  if (last < formula.length) result.parts.push(formula.slice(last))
  return result
}

function translate(t: Template, rows: number, cols: number): string | undefined {
  if (rows > t.maxRow || cols > t.maxCol) return
  return t.parts.map(part => {
    if (typeof part === "string") return part
    if ("row" in part) return part.row + rows
    const col = columnName(part.col + cols)
    return part.lower ? col.toLowerCase() : col
  }).join("")
}

export class FormulaGroups {
  private readonly shared = new Map<number, SharedMaster | null>()
  private readonly arrays: ArrayMaster[] = []

  record(cell: SourceCell, range: SheetMerge | null, hasRef: boolean): void {
    const info = cell.formulaInfo
    if (!info || !hasRef && cell.formula === true) return
    const master = range && info.ref && typeof cell.formula === "string" && cell.row === range.r1 && cell.col === range.c1
      ? { range, formula: cell.formula, ref: info.ref } : null
    if (info.kind === "array") {
      if (master && (master.range.r1 !== master.range.r2 || master.range.c1 !== master.range.c2)) this.arrays.push(master)
    } else if (info.index !== undefined) {
      this.shared.set(info.index, this.shared.has(info.index) ? null : master)
    }
  }

  expand(collector: SheetCells, first: number): void {
    if (collector.full) return
    const cells = collector.cells
    if (this.shared.size) for (let i = first; i < cells.length; i++) {
      const cell = cells[i], info = cell.formulaInfo
      if (cell.formula !== true || info?.kind !== "shared" || info.index === undefined) continue
      const master = this.shared.get(info.index)
      if (!master) continue
      const { r1, r2, c1, c2 } = master.range
      if (cell.row < r1 || cell.row > r2 || cell.col < c1 || cell.col > c2) continue
      master.followers ??= []
      master.followers.push(cell)
    }
    for (const master of this.shared.values()) {
      if (!master?.followers) continue
      const t = template(master.formula)
      if (!t) continue
      const { r1, c1 } = master.range
      for (const cell of master.followers) {
        const text = translate(t, cell.row - r1, cell.col - c1)
        if (text && !collector.expandFormula(cell, text)) return
      }
    }
    if (this.arrays.length) this.expandArrays(collector, first)
  }

  private expandArrays(collector: SheetCells, first: number): void {
    // 배열은 식 하나를 그대로 공유한다.
    const cells = collector.cells.slice(first).filter(c => c.formula === undefined).sort((a, b) => a.row - b.row)
    const starts = this.arrays.sort((a, b) => a.range.r1 - b.range.r1)
    const ends = starts.map((_, i) => i).sort((a, b) => starts[a].range.r2 - starts[b].range.r2)
    const count = new Int32Array(MAX_SHEET_COLS + 1), index = new Int32Array(MAX_SHEET_COLS + 1)
    function update(id: number, delta: number) {
      const { c1, c2 } = starts[id].range
      for (let i = c1 + 1; i <= MAX_SHEET_COLS; i += i & -i) { count[i] += delta; index[i] ^= id }
      for (let i = c2 + 2; i <= MAX_SHEET_COLS; i += i & -i) { count[i] -= delta; index[i] ^= id }
    }
    function uniqueMasterAt(col: number): ArrayMaster | undefined {
      let n = 0, id = 0
      for (let i = col + 1; i > 0; i -= i & -i) { n += count[i]; id ^= index[i] }
      return n === 1 ? starts[id] : undefined
    }
    let start = 0, end = 0
    for (const cell of cells) {
      while (start < starts.length && starts[start].range.r1 <= cell.row) update(start++, 1)
      while (end < ends.length && starts[ends[end]].range.r2 < cell.row) update(ends[end++], -1)
      const master = uniqueMasterAt(cell.col)
      if (master && !collector.expandFormula(cell, master.formula, { kind: "array", ref: master.ref })) return
    }
  }
}
