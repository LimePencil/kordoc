import { elementChildren } from "../shared/xml.js"

export const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
export const NS_REL_STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"
const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
const SUPPORTED = new Set([
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  "http://purl.oclc.org/ooxml/spreadsheetml/main",
  NS_REL, NS_REL_STRICT,
])

/** 선택한 분기는 제자리에 둬야 접두사 선언이 남는다. 직계 자식을 읽을 때만 감싼 요소를 건너뛴다. */
export function sheetElements(parent: Element): Element[] {
  const pending = elementChildren(parent)
  if (!pending.some(el => el.localName === "AlternateContent")) return pending
  const out: Element[] = []
  pending.reverse()
  while (pending.length) {
    const el = pending.pop()!
    if (el.localName !== "AlternateContent" || el.namespaceURI !== MC_NS) { out.push(el); continue }
    const branch = elementChildren(el)[0]
    if (branch) for (const child of elementChildren(branch).reverse()) pending.push(child)
  }
  return out
}

export const sheetChildren = (el: Element, name: string): Element[] => sheetElements(el).filter(c => c.localName === name && c.namespaceURI === el.namespaceURI)

export function styleItems(styles: Document, group: string, name: string): Element[] {
  const el = sheetChildren(styles.documentElement, group)[0]
  return el ? sheetChildren(el, name) : []
}

function namespaceOf(choice: Element, prefix: string): string | null {
  for (let n: Node | null = choice; n?.nodeType === 1; n = n.parentNode) {
    const uri = (n as Element).getAttribute(`xmlns:${prefix}`)
    if (uri !== null) return uri
  }
  return null
}

/** ISO/IEC 29500-3 §10.2. 문자열·서식 번호를 매기기 전에 지원하는 첫 Choice 또는 Fallback 한 벌만 남긴다. */
export function selectAlternates(root: Element, supported: ReadonlySet<string | null> = SUPPORTED): void {
  for (const alt of Array.from(root.getElementsByTagNameNS(MC_NS, "AlternateContent"))) {
    const branches = elementChildren(alt).filter(el => el.namespaceURI === MC_NS)
    const selected = branches.find(el => {
      if (el.localName !== "Choice") return false
      const requires = el.getAttribute("Requires")?.trim()
      return requires && requires.split(/\s+/).every(prefix => supported.has(namespaceOf(el, prefix)))
    }) ?? branches.find(el => el.localName === "Fallback")
    for (const child of Array.from(alt.childNodes)) if (child !== selected) alt.removeChild(child)
  }
}
