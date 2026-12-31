import type { SheetCell } from "../types.js"
import type { SheetCells } from "./sheet-cells.js"

export type SourceCell = Pick<SheetCell, "pageNumber" | "row" | "col" | "formula" | "formulaInfo" | "numberFormat">

export function addXmlCell(cells: SheetCells, cell: SourceCell, type: string, text: string | undefined): void {
  const isString = type === "str" || type === "s" || type === "inlineStr" || type === "String"
  if (text === undefined || (!isString && !text.trim())) {
    if (cell.formula) cells.add({ ...cell, formula: cell.formula, type: "uncached", raw: null })
    return
  }
  if (type === "n" || type === "Number") {
    const raw = Number(text)
    if (Number.isFinite(raw) && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text.trim())) {
      cells.add({ ...cell, type: "number", raw, ...(String(raw) !== text ? { literal: text } : {}) })
      return
    }
  } else if (type === "b" || type === "Boolean") {
    const value = text.trim()
    if (/^(?:0|1|true|false)$/.test(value)) {
      cells.add({ ...cell, type: "boolean", raw: value === "1" || value === "true" })
      return
    }
  }
  const kind = type === "e" || type === "Error" ? "error" : type === "d" || type === "DateTime" ? "date" : "string"
  cells.add({ ...cell, type: kind, raw: text })
}
