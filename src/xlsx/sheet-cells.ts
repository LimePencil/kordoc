import type { ParseWarning, SheetCell } from "../types.js"
import { MAX_TABLE_CELLS } from "../table/builder.js"
import { MAX_SHEET_TEXT } from "./sheet-blocks.js"

export class SheetCells {
  readonly cells: SheetCell[] = []
  private left = MAX_SHEET_TEXT
  full = false

  constructor(private readonly warnings: ParseWarning[]) {}

  add(cell: SheetCell): void {
    if (this.full) return
    const length = (typeof cell.raw === "string" ? cell.raw.length : 0)
      + (cell.type === "number" ? cell.literal?.length ?? 0 : 0)
      + (cell.type === "nonfinite" ? cell.bits.length : 0)
      + (typeof cell.formula === "string" ? cell.formula.length : 0)
      + (cell.formulaInfo?.ref?.length ?? 0) + (cell.numberFormat?.code?.length ?? 0)
    if (this.cells.length >= MAX_TABLE_CELLS || length > this.left) {
      this.full = true
      this.warnings.push({
        code: "PARTIAL_PARSE", page: cell.pageNumber, row: cell.row + 1, sheetIssue: "metadata-limit",
        message: "통합 문서 원본 값의 칸 수 또는 글자 수 상한을 넘어 뒤 칸은 sheetCells에 담지 않았습니다",
      })
      return
    }
    this.left -= length
    this.cells.push(cell)
  }
}
