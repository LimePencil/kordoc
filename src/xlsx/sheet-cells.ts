import type { ParseWarning, SheetCell } from "../types.js"
import { MAX_TABLE_CELLS } from "../table/builder.js"
import { MAX_SHEET_TEXT } from "./sheet-blocks.js"

export class SheetCells {
  readonly cells: SheetCell[] = []
  private left = MAX_SHEET_TEXT
  private readonly expanded: SheetCell[] = []
  private readonly inferredInfo: SheetCell[] = []
  private formulaLimit?: ParseWarning
  full = false

  constructor(private readonly warnings: ParseWarning[]) {}

  private warnFormulaLimit(cell: SheetCell): void {
    if (this.formulaLimit) return
    this.formulaLimit = {
      code: "PARTIAL_PARSE", page: cell.pageNumber, row: cell.row + 1, sheetIssue: "metadata-limit",
      message: "통합 문서 원본 값의 글자 수 상한을 넘어 일부 공유·배열 수식을 풀어 쓰지 않았습니다",
    }
    this.warnings.push(this.formulaLimit)
  }

  expandFormula(cell: SheetCell, formula: string, info?: NonNullable<SheetCell["formulaInfo"]>): boolean {
    if (typeof cell.formula === "string") return true
    cell.formula ??= true
    if (this.full || this.formulaLimit) return false
    const extra = cell.formulaInfo ? undefined : info
    const length = formula.length + (extra?.ref?.length ?? 0)
    if (length > this.left) {
      this.warnFormulaLimit(cell)
      return false
    }
    this.left -= length
    this.expanded.push(cell)
    cell.formula = formula
    if (extra) {
      this.inferredInfo.push(cell)
      cell.formulaInfo = extra
    }
    return true
  }

  private reclaimFormulaSpace(length: number): void {
    while (length > this.left) {
      const prior = this.expanded.pop()
      if (!prior || typeof prior.formula !== "string") break
      this.warnFormulaLimit(prior)
      this.left += prior.formula.length
      prior.formula = true
      delete prior.formulaNameIndices
      if (this.inferredInfo.at(-1) === prior) {
        this.inferredInfo.pop()
        this.left += prior.formulaInfo?.ref?.length ?? 0
        delete prior.formulaInfo
      }
    }
  }

  add(cell: SheetCell): void {
    if (this.full) return
    const length = (typeof cell.raw === "string" ? cell.raw.length : 0)
      + (cell.type === "number" ? cell.literal?.length ?? 0 : 0)
      + (cell.type === "nonfinite" ? cell.bits.length : 0)
      + (typeof cell.formula === "string" ? cell.formula.length : 0)
      + (cell.formulaInfo?.ref?.length ?? 0) + (cell.numberFormat?.code?.length ?? 0)
    if (length > this.left && this.cells.length < MAX_TABLE_CELLS) this.reclaimFormulaSpace(length)
    if (this.cells.length >= MAX_TABLE_CELLS || length > this.left) {
      this.full = true
      const warning: ParseWarning = {
        code: "PARTIAL_PARSE", page: cell.pageNumber, row: cell.row + 1, sheetIssue: "metadata-limit",
        message: "통합 문서 원본 값의 칸 수 또는 글자 수 상한을 넘어 뒤 칸은 sheetCells에 담지 않았습니다",
      }
      if (this.formulaLimit) Object.assign(this.formulaLimit, warning)
      else this.warnings.push(warning)
      return
    }
    this.left -= length
    this.cells.push(cell)
  }
}
