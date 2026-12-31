import type { FileType, ParseWarning } from "../types.js"
import { cutIndex } from "../utils.js"

const SHOWN = 20

export const isSpreadsheet = (fileType?: FileType) => fileType === "xls" || fileType === "xlsx"

/** MCP 본문과 청크가 들어갈 자리를 남긴다. */
export function partialWarnings(warnings?: ParseWarning[], mode: "detail" | "summary" = "detail", fileType?: FileType): ParseWarning[] | undefined {
  const spreadsheet = isSpreadsheet(fileType)
  const partial = warnings?.filter(w => w.code === "PARTIAL_PARSE" || ((spreadsheet || w.sheetIssue === "grid") && w.code === "TRUNCATED_TABLE"))
  if (!partial?.length) return
  const shown = partial.slice(0, partial.length > SHOWN ? SHOWN - 1 : SHOWN).map(w => {
    if (mode === "summary") {
      const message = w.sheetIssue === "format" ? "일부만 지원하는 시트 형식입니다. 결과를 원본과 대조하세요."
        : w.sheetIssue === "grid" ? "시트의 표를 칸별 문단으로 읽었습니다."
        : "문서를 일부만 읽었습니다. 결과를 원본과 대조하세요."
      return { code: w.code, page: w.page, ...(w.sheetIssue && { sheetIssue: w.sheetIssue }), ...(w.nextPage && { nextPage: w.nextPage }), message }
    }
    return w.message.length > 500 ? { ...w, message: w.message.slice(0, cutIndex(w.message, 500)) + "…" } : w
  })
  if (shown.length < partial.length) shown.push({ code: "PARTIAL_PARSE", message: `부분 읽기 경고 ${partial.length - shown.length}건 더` })
  return shown
}

export function writeWarningLines(fileName: string, warnings: ParseWarning[] | undefined, write: (line: string) => void): void {
  if (!warnings?.length) return
  for (const w of warnings.slice(0, SHOWN)) {
    write(`⚠️ ${fileName}${w.page ? ` ${w.page}쪽` : ""}: ${w.message.replace(/\s+/g, " ")} (${w.code})`)
  }
  if (warnings.length > SHOWN) write(`⚠️ ${fileName}: 경고 ${warnings.length - SHOWN}건 더 (--format json 의 warnings 에 전부)`)
}
