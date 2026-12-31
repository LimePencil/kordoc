import type { LenientCfbContainer } from "../hwp5/cfb-lenient.js"

const WORKBOOK_NAMES = [/^Workbook$/i, /^Book$/i]

export function isWorkbookStream(name: string): boolean {
  return WORKBOOK_NAMES.some(pattern => pattern.test(name))
}

export function workbookStreamNames(cfb: LenientCfbContainer): string[] {
  return WORKBOOK_NAMES.map(pattern => cfb.rootStreamName(pattern)).filter(name => name !== undefined)
}
