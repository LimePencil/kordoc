import assert from "node:assert/strict"
import { readFile } from "node:fs/promises"
import { test } from "node:test"
import { Worker } from "node:worker_threads"
import { readCell8 } from "../src/cell/runtime.js"
import { toArrayBuffer } from "../src/utils.js"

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
