import type { FormulaSheets } from "./formula-links.js"
import type { DefinedName } from "./defined-names.js"
import type { SheetCell } from "../types.js"
import type { SheetCells } from "../xlsx/sheet-cells.js"
import { dataTable } from "./data-table.js"
import { a1, formulaText } from "./formula-text.js"
import { OP_ARRAY, OP_SHRFMLA, OP_TABLE, type BiffRecord } from "./record.js"

type Group = {
  r1: number; r2: number; c1: number; c2: number
  count: number
  conflict?: boolean
  cells: SheetCell[]
} & ({ kind: "shared" | "array"; tokens: Buffer; extra?: Buffer } | { kind: "table"; text: string })

// [MS-XLS] 2.4.260 ShrFmla의 첫 사용 칸은 범위 안에만 있으면 된다.
// 2.4.4 Array는 왼쪽 위 칸이 기준이며 범위의 모든 칸이 같은 식을 쓴다.
function definition(record: BiffRecord | undefined, cell: SheetCell, shared: boolean): Group | undefined {
  if (record?.opcode !== (shared ? OP_SHRFMLA : OP_ARRAY)) return
  const data = record.data
  const start = shared ? 10 : 14
  if (data.length <= start) return
  const end = start + data.readUInt16LE(start - 2)
  if (end <= start || end > data.length) return
  const extra = end < data.length ? data.subarray(end) : undefined
  const r1 = data.readUInt16LE(0), r2 = data.readUInt16LE(2), c1 = data[4], c2 = data[5]
  if (cell.row < r1 || cell.row > r2 || cell.col < c1 || cell.col > c2) return
  if (!shared && (cell.row !== r1 || cell.col !== c1)) return
  const area = (r2 - r1 + 1) * (c2 - c1 + 1)
  const count = shared ? data[7] : area
  return { r1, r2, c1, c2, count, kind: shared ? "shared" : "array", tokens: data.subarray(start, end), extra, cells: [] }
}

// [MS-XLS] 2.5.198.58 PtgExp·2.5.198.92 PtgTbl이 직접 가리킨 기준 칸만 찾고 범위를 펼치지 않는다.
// https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/5b2a3be1-7d98-4632-ac94-671c44d442c7
export class FormulaGroups {
  private readonly groups = new Map<number, Group | undefined>()

  add(cell: SheetCell, data: Buffer, next: BiffRecord | undefined): void {
    if (data.length < 27) return
    const shared = !!(data[14] & 8), table = data[22] === 2
    const row = data.readUInt16LE(23), col = data.readUInt16LE(25)
    if (col > 255) return
    const key = row * 256 + col
    if (data.length !== 27 || data.readUInt16LE(20) !== 5 || (table ? shared : data[22] !== 1)) {
      const group = this.groups.get(key)
      if (group) group.conflict = true
      return
    }
    const anchor = cell.row === row && cell.col === col
    if (anchor) {
      if (this.groups.has(key)) this.groups.set(key, undefined)
      else if (table) {
        if (next?.opcode !== OP_TABLE) return
        const master = dataTable(next.data, row, col)
        if (master) this.groups.set(key, { ...master, kind: "table", cells: [] })
      } else {
        const master = definition(next, cell, shared)
        if (master) this.groups.set(key, master)
      }
    }
    const group = this.groups.get(key)
    if (!group) return
    const { r1, r2, c1, c2, cells } = group
    if ((!anchor && (next?.opcode === OP_ARRAY || next?.opcode === OP_SHRFMLA || next?.opcode === OP_TABLE))
      || table !== (group.kind === "table") || shared !== (group.kind === "shared")
      || cell.row < r1 || cell.row > r2 || cell.col < c1 || cell.col > c2) {
      group.conflict = true
      return
    }
    const prev = cells.at(-1)
    if ((group.count > 0 && cells.length >= group.count)
      || (prev && (cell.row < prev.row || (cell.row === prev.row && cell.col <= prev.col)))) {
      this.groups.set(key, undefined)
      return
    }
    cells.push(cell)
  }

  // 일부 문서는 ShrFmla.cUse가 0이거나 범위 넓이보다 크다. 시트가 온전하면 실제 참조만 쓰되
  // 같은 좌표에 다른 값까지 기록한 경우는 제외한다. 불일치가 있는 시트에서만 한 번 검사한다.
  private duplicateCounts(cells: SheetCell[]): Map<number, number> {
    const counts = new Map<number, number>()
    for (const group of this.groups.values()) {
      if (group?.kind !== "shared" || group.conflict || group.cells.length === group.count) continue
      for (const cell of group.cells) counts.set(cell.row * 256 + cell.col, 0)
    }
    if (!counts.size) return counts
    const page = cells.at(-1)?.pageNumber
    for (let i = cells.length - 1; i >= 0 && cells[i].pageNumber === page; i--) {
      const key = cells[i].row * 256 + cells[i].col
      const n = counts.get(key)
      if (n !== undefined) counts.set(key, n + 1)
    }
    return counts
  }

  expand(collector: SheetCells, complete: boolean, sheetNames?: FormulaSheets, definedName?: DefinedName): void {
    let counts: Map<number, number> | undefined
    const context = definedName && { definedName }
    for (const group of this.groups.values()) {
      if (!group) continue
      if (group.cells.length !== group.count) {
        if (!complete || group.kind !== "shared" || group.conflict) continue
        counts ??= this.duplicateCounts(collector.cells)
        if (group.cells.some(cell => counts!.get(cell.row * 256 + cell.col) !== 1)) continue
      }
      const { r1, c1, r2, c2, cells } = group
      if (group.kind === "table") {
        for (const cell of cells) if (!collector.expandFormula(cell, group.text)) return
        continue
      }
      const { kind, tokens, extra } = group
      const ref = a1(r1, c1) + ":" + a1(r2, c2)
      const array = kind === "array" ? formulaText(tokens, undefined, sheetNames, context, extra) : undefined
      for (const cell of cells) {
        const text = kind === "shared" ? formulaText(tokens, cell, sheetNames, context, extra) : array
        if (text && !collector.expandFormula(cell, text, { kind, ref })) return
      }
    }
  }
}
