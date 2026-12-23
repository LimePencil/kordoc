import assert from "node:assert/strict"
import { readFile } from "node:fs/promises"
import { test } from "node:test"
import { Worker } from "node:worker_threads"
import { readCell8 } from "../src/cell/runtime.js"
import { parseCell } from "../src/parse.js"
import { toArrayBuffer } from "../src/utils.js"

test("parseCell rejects unsupported input before and after reading a Cell8 workbook", async () => {
  const invalid = new ArrayBuffer(2)
  const cold = await parseCell(invalid)
  const input = toArrayBuffer(await readFile(new URL("./fixtures/cell/ledger-native.cell", import.meta.url)))
  assert.equal((await parseCell(input)).success, true)
  const warm = await parseCell(invalid)
  for (const result of [cold, warm]) {
    assert.equal(result.success, false)
    assert.equal(result.fileType, "cell")
    assert.equal(result.code, "UNSUPPORTED_FORMAT")
  }
})

test("Cell8 releases all failed jobs before the caller retries a full batch", async t => {
  const input = toArrayBuffer(await readFile(new URL("./fixtures/cell/ledger-native.cell", import.meta.url)))
  const batch = () => Array.from({ length: 8 }, () => readCell8(input, { sheetIndices: [1] }))

  // Simulate a missing WASI asset without touching package files or other test processes.
  const unavailable = t.mock.method(Worker.prototype, "postMessage", function (this: Worker) {
    queueMicrotask(() => this.emit("message", { kind: "load" }))
  })
  const failed = await Promise.allSettled(batch())
  unavailable.mock.restore()
  for (const outcome of failed) {
    assert.equal(outcome.status, "rejected")
    assert.equal(outcome.reason.code, "MISSING_DEPENDENCY")
  }

  const recovered = await Promise.all(batch())
  for (const workbook of recovered) assert.equal(workbook.sourceSheetCount, 2)
})

test("번들에 포함된 Untack 바이너리 모듈로 XLS를 세 API에서 읽는다", async () => {
  const untack = await import("../src/cell/untack/untack.mjs")
  const input = await readFile(new URL("./fixtures/xls/budget.xls", import.meta.url))
  const [markdown, workbook, spreadsheet] = await Promise.all([
    untack.loadUntack({ input }), untack.loadUntackWorkbook({ input }), untack.loadUntackSpreadsheet({ input }),
  ])
  assert.match(markdown(input).markdown, /2025년도 부서별 예산 편성/)
  assert.equal(workbook(input).format, "biff8_spreadsheet")
  assert.equal(spreadsheet(input).sheets.length, 1)
})
