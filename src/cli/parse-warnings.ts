import type { ParseWarning } from "../types.js"

export function writeParseWarnings(fileName: string, warnings: ParseWarning[], prefix = "[kordoc]"): void {
  const SHOWN = 20
  for (const w of warnings.slice(0, SHOWN)) {
    process.stderr.write(`${prefix} ⚠️ ${fileName}${w.page ? ` ${w.page}쪽` : ""}: ${w.message.replace(/\s+/g, " ")} (${w.code})\n`)
  }
  if (warnings.length > SHOWN) process.stderr.write(`${prefix} ⚠️ ${fileName}: 경고 ${warnings.length - SHOWN}건 더 (--format json 의 warnings 에 전부)\n`)
}
