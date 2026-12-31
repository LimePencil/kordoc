import { test } from "node:test"
import assert from "node:assert/strict"
import { extractSheetCells } from "../src/xls/cell.js"
import { OP_BOF, OP_EOF, OP_FORMULA, readRecords } from "../src/xls/record.js"
import { MAX_SHEET_TEXT } from "../src/xlsx/sheet-blocks.js"
import { SheetCells } from "../src/xlsx/sheet-cells.js"
import type { ParseWarning } from "../src/types.js"
import { rec } from "./review51-xls.js"

function formula(row: number, hex: string): Buffer {
  const tokens = Buffer.from(hex.replaceAll(" ", ""), "hex")
  const head = Buffer.alloc(22)
  head.writeUInt16LE(row)
  head.writeDoubleLE(row, 6)
  head.writeUInt16LE(tokens.length, 20)
  return rec(OP_FORMULA, Buffer.concat([head, tokens]))
}

test("BIFF8 시트 참조를 풀어 쓴 식만 거두어 직접 읽은 수식을 보존한다", () => {
  const warnings: ParseWarning[] = []
  const collector = new SheetCells(warnings)
  const sheetNames = Object.assign(new Map([[0, "'표'!"]]), {
    linkedNames: new Map([[1, [{ kind: "item" as const, text: "'[1]'!N" }]]]),
  })
  // 앞쪽 칸에는 '표'!A1, '표'!#REF!, '[1]'!N, 1+2만큼 자리가 남는다.
  const raw = "x".repeat(MAX_SHEET_TEXT - 25)
  collector.add({ pageNumber: 1, row: 0, col: 0, type: "string", raw })
  const bof = rec(OP_BOF, Buffer.from("00061000000000000000000000000000", "hex"))
  const records = readRecords(Buffer.concat([
    bof,
    formula(1, "19400001 5a0000000000c0"),
    formula(2, "5c000000000000"),
    formula(3, "59010001000000"),
    formula(4, "1e0100 19400001 1e0200 03"),
    rec(OP_EOF), bof, formula(0, "1e3930 1e3930 03 1e3930 03"), rec(OP_EOF),
  ]))
  const capture = { collector, formats: [], sheetNames }
  const { endIndex } = extractSheetCells(records, 0, [], undefined, undefined, undefined, { ...capture, pageNumber: 2 })
  assert.deepEqual(collector.cells.slice(1).map(c => c.formula), ["'표'!A1", "'표'!#REF!", "'[1]'!N", "1+2"])
  extractSheetCells(records, endIndex, [], undefined, undefined, undefined, { ...capture, pageNumber: 3 })
  assert.deepEqual(collector.cells.slice(1).map(c => c.formula), [true, true, true, "1+2", "12345+12345+12345"])
  assert.deepEqual(warnings.map(w => [w.sheetIssue, w.page, w.row]), [["metadata-limit", 2, 4]])
})
