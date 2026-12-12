import { parentPort } from "node:worker_threads"

let extract
parentPort.on("message", async ({ bytes, options, maxOutputBytes }) => {
  try {
    extract ??= await (await import("./untack/untack.mjs")).loadUntackSpreadsheet()
  } catch {
    parentPort.postMessage({ kind: "load" })
    return
  }

  try {
    const workbook = extract(bytes, { ...options, maxOutputBytes })
    parentPort.postMessage({ kind: "success", workbook })
  } catch (error) {
    parentPort.postMessage({ kind: "parse", code: error?.code })
  }
})
