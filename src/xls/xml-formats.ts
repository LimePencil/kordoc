import { SPREADSHEET_NS as NS } from "../detect.js"
import { childrenByLocalName } from "../shared/xml.js"
import { displayNumberFormat, type NumberFormat } from "../xlsx/parser.js"

const EXCEL_NS = "urn:schemas-microsoft-com:office:excel"
const NAMED_FORMATS = new Map([
  ["Fixed", "0.00"], ["Standard", "#,##0.00"], ["Percent", "0.00%"],
  ["Short Date", "yyyy-mm-dd"], ["Long Date", "yyyy년 m월 d일 aaaa"],
  ["Short Time", "hh:mm"], ["Long Time", "h:mm:ss AM/PM"],
])

interface XmlStyle {
  code: string
  format: NumberFormat | null
}
export interface XmlFormats {
  styles: Map<string, XmlStyle>
  date1904: boolean
}

export function xmlFormats(root: Element): XmlFormats {
  const workbook = childrenByLocalName(root, "ExcelWorkbook").find(el => el.namespaceURI === EXCEL_NS)
  const epoch = workbook && childrenByLocalName(workbook, "Date1904").find(el => el.namespaceURI === EXCEL_NS)
  const date1904 = !!epoch && !/^(?:0|false)$/i.test(epoch.textContent?.trim() ?? "")
  const styles = new Map<string, XmlStyle>()
  const parents = new Map<string, string>()
  const list = childrenByLocalName(root, "Styles").find(el => el.namespaceURI === NS)
  if (list) for (const style of childrenByLocalName(list, "Style")) {
    const id = style.getAttributeNS(NS, "ID")
    if (!id || style.namespaceURI !== NS) continue
    const number = childrenByLocalName(style, "NumberFormat").find(el => el.namespaceURI === NS)
    if (number) {
      const code = number.getAttributeNS(NS, "Format") ?? ""
      styles.set(id, { code, format: displayNumberFormat(NAMED_FORMATS.get(code) ?? code, date1904) })
    } else if (id !== "Default") parents.set(id, style.getAttributeNS(NS, "Parent") ?? "Default")
  }
  for (const child of parents.keys()) {
    const chain: string[] = []
    let id = child
    while (parents.has(id)) {
      chain.push(id)
      const parent = parents.get(id)!
      parents.delete(id)
      id = parent
    }
    const inherited = styles.get(id)
    if (inherited) for (const key of chain) styles.set(key, inherited)
  }
  return { styles, date1904 }
}

export function formattedXmlValue(formats: XmlFormats, style: string, text: string, type: string | null): string | null {
  if (type !== "Number" && type !== "DateTime") return null
  const format = formats.styles.get(style)?.format
  if (!format) return null
  if (type === "Number") return format(text)
  const value = text.trim()
  if (!/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3})?$/.test(value)) return null
  const date = new Date(value + "Z")
  if (!Number.isFinite(date.getTime()) || !date.toISOString().startsWith(value)) return null
  const serial = date.getTime() / 86400000 + 25569
  return format(String(serial - (formats.date1904 ? 1462 : serial < 61 ? 1 : 0)))
}
