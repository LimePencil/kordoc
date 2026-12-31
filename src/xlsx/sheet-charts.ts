/**
 * XLSX 시트의 차트·SmartArt: 시트 → 그리기 파트(xl/drawings/drawingN.xml) → 차트 파트(xl/charts/chartN.xml)·SmartArt 데이터.
 * 그리기 파트에 놓인 차례대로 표·목록 블록을 만든다. 종전에는 시트 칸 글만 읽고 차트를 버렸다.
 */
import type JSZip from "jszip"
import { DOMParser } from "../xml/dom.js"
import { childrenByLocalName, findChildByLocalName, localName } from "../shared/xml.js"
import { blipEmbedId, getAttr } from "../docx/xml.js"
import { cleanImageAlt } from "../shared/image-alt.js"
import { readZipEntry } from "../hwpx/parser-shared.js"
import { parseChartXml, readsAsXml, smartArtBlocks } from "../shared/chart-xml.js"
import { budgetedChartBlocks } from "../shared/chart-budget.js"
import { stripDtd } from "../utils.js"
import { escapeLiteralDollar, type TableCellBudget } from "../table/builder.js"
import { escapeLiteralTags } from "../script-tags.js"
import type { IRBlock, ParseWarning } from "../types.js"
import type { SheetTextBudget } from "./sheet-blocks.js"
import { NS_REL, NS_REL_STRICT, selectAlternates } from "./markup.js"

const DRAWING_NAMESPACES = new Set([
  NS_REL, NS_REL_STRICT,
  "http://schemas.openxmlformats.org/drawingml/2006/main",
  "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
  "http://schemas.openxmlformats.org/drawingml/2006/chart",
  "http://schemas.openxmlformats.org/drawingml/2006/diagram",
  "http://purl.oclc.org/ooxml/drawingml/main",
  "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing",
  "http://purl.oclc.org/ooxml/drawingml/chart",
  "http://purl.oclc.org/ooxml/drawingml/diagram",
  null, // Requires 접두사 선언이 빠진 그리기 파트는 종전처럼 Choice를 읽는다.
])

/** base 파트 기준 상대 경로 → zip 경로("xl/worksheets/sheet1.xml" + "../drawings/drawing1.xml" → "xl/drawings/drawing1.xml") */
export function resolvePart(base: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1)
  const parts = base.split("/").slice(0, -1)
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop()
    else if (seg && seg !== ".") parts.push(seg)
  }
  return parts.join("/")
}

const relsPathOf = (part: string) => {
  const i = part.lastIndexOf("/")
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`
}

/** 파트의 관계(_rels/이름.rels). 속성 따옴표 종류·이름공간 접두사·문자 참조는 XML 표기일 뿐이라 DOM 으로 읽는다:
 *  큰따옴표와 접두사 없는 꼴만 찾던 정규식은 Id='rId1' 로 적은 관계를 놓쳐 메모·링크·차트·그림이 경고 없이 빠졌다 */
export async function readRels(zip: JSZip, part: string): Promise<Array<{ id: string; type: string; target: string; external: boolean }>> {
  const file = zip.file(relsPathOf(part))
  if (!file) return []
  // 압축 해제 상한을 넘거나 깨진 엔트리의 오류는 삼키지 않는다: 시트를 못 읽었다는 경고가 된다
  const xml = stripDtd(await readZipEntry(file, "xml"))
  let root: Element
  try {
    root = new DOMParser().parseFromString(xml, "text/xml").documentElement as unknown as Element
  } catch {
    return [] // XML 이 아닌 관계 파트: 관계가 없는 것과 같다. 시트 글은 그대로 낸다
  }
  return childrenByLocalName(root, "Relationship").map(rel => ({
    id: rel.getAttribute("Id") ?? "",
    type: rel.getAttribute("Type") ?? "",
    target: rel.getAttribute("Target") ?? "",
    external: rel.getAttribute("TargetMode") === "External",
  })).filter(r => r.id && r.target)
}

/**
 * 통합 문서에서 읽은 도형·메모·차트 파트. 시트 관계 여럿이 같은 파트를 가리키면 관계마다 다시 풀어 냈다(3.6KB XLSX 관계 400개가
 * 10만 자 도형 파트 하나를 가리켜 마크다운 4,000만 자). 파트 경로로 한 번만 읽고 뒤 관계는 건너뛰며 repeats 에 센다
 */
export interface SheetPartReads {
  seen: Set<string>
  repeats: number
  /** 스레드 댓글 작성자 id → 표시 이름(xl/persons). 스레드 댓글이 있는 시트를 처음 만날 때 읽는다 */
  persons?: Map<string, string>
}

export const sheetPartReads = (): SheetPartReads => ({ seen: new Set(), repeats: 0 })

export function firstRead(reads: SheetPartReads | undefined, kind: string, path: string): boolean {
  if (!reads) return true
  const key = `${kind}:${path}`
  if (reads.seen.has(key)) { reads.repeats++; return false }
  reads.seen.add(key)
  return true
}

interface ChartOptions {
  page: number
  warnings: ParseWarning[]
  cells: TableCellBudget
}

async function chartBlocks(file: JSZip.JSZipObject, smartArt: boolean, { page, warnings, cells }: ChartOptions): Promise<IRBlock[]> {
  const broken = (reason: string) => warnings.push({ code: "PARTIAL_PARSE", page, message: `XLSX 차트·SmartArt 파트를 읽지 못해 건너뜁니다(${file.name}): ${reason}` })
  try {
    const xml = await readZipEntry(file, "xml")
    if (smartArt) {
      const blocks = smartArtBlocks(xml, page)
      if (blocks.length) return blocks
    } else {
      const chart = parseChartXml(xml, warnings)
      if (chart) return budgetedChartBlocks(chart, cells, page)
    }
    if (!readsAsXml(xml)) broken("XML 이 아닙니다")
  } catch (err) {
    broken(err instanceof Error ? err.message : String(err))
  }
  return []
}

export type SheetDrawingItem =
  | { kind: "text"; text: string }
  | { kind: "picture"; part?: string; alt?: string }
  | { kind: "chart"; blocks: IRBlock[] }

function* drawingObjects(doc: Document): Generator<Element> {
  const stack: Array<{ list: ArrayLike<Node>; i: number }> = [{ list: doc.childNodes, i: 0 }]
  while (stack.length) {
    const top = stack[stack.length - 1]
    if (top.i >= top.list.length) { stack.pop(); continue }
    const node = top.list[top.i++] as Element
    if (node.nodeType !== 1) continue
    const name = localName(node)
    if (name === "pic" || name === "sp" || name === "chart" || name === "relIds") {
      yield node
      continue
    }
    stack.push({ list: node.childNodes, i: 0 })
  }
}

/**
 * 시트 그리기 파트의 도형·글상자 글(xdr:sp > xdr:txBody 의 a:p) — 놓인 차례대로 문단 하나씩. 칸 밖에 띄운 안내 글도 문서 내용이다
 * (XLS 글상자·도형 글과 같다). 차트 틀(graphicFrame)은 도형이 아니라 여기에 안 든다.
 * 도형 글도 시트 표 글자 예산(budget)에 든다: 넘는 글부터 빼고 budget.shapeCut 에 센다
 */
export async function sheetShapeTexts(zip: JSZip, sheetPath: string, reads?: SheetPartReads, budget?: SheetTextBudget): Promise<string[]> {
  const out: string[] = []
  for (const item of await sheetDrawingItems(zip, sheetPath, reads, budget)) if (item.kind === "text") out.push(item.text)
  return out
}

export async function sheetDrawingItems(
  zip: JSZip, sheetPath: string, reads?: SheetPartReads, budget?: SheetTextBudget,
  { pictures, alt, charts }: { pictures?: boolean; alt?: boolean; charts?: ChartOptions } = {},
): Promise<SheetDrawingItem[]> {
  const out: SheetDrawingItem[] = []
  for (const drawingRel of await readRels(zip, sheetPath)) {
    if (drawingRel.external || !drawingRel.type.endsWith("/drawing")) continue
    const drawingPath = resolvePart(sheetPath, drawingRel.target)
    const file = zip.file(drawingPath)
    if (!file || !firstRead(reads, "shapes", drawingPath)) continue
    const xml = stripDtd(await readZipEntry(file, "xml"))
    const doc = new DOMParser().parseFromString(xml, "text/xml")
    if (xml.includes("AlternateContent")) selectAlternates(doc.documentElement, DRAWING_NAMESPACES)
    let rels: Map<string, string | null> | undefined
    for (const sp of drawingObjects(doc)) {
      const name = localName(sp)
      if (name === "chart" || name === "relIds") {
        if (!charts) continue
        const id = getAttr(sp, name === "chart" ? "id" : "dm")
        if (!id) continue
        rels ??= await drawingTargets(zip, drawingPath)
        const part = rels.get(id)
        if (!part) continue
        const target = zip.file(part)
        if (!target || !firstRead(reads, "chart", part)) continue
        const blocks = await chartBlocks(target, name === "relIds", charts)
        if (blocks.length) out.push({ kind: "chart", blocks })
        continue
      }
      if (pictures) {
        const blip = pictureBlip(sp)
        const embed = blip && blipEmbedId(blip)
        if (embed) {
          rels ??= await drawingTargets(zip, drawingPath)
          const part = rels.get(embed)
          if (part === null) out.push({ kind: "picture" })
          else if (part) {
            const description = alt && pictureAlt(sp)
            out.push({ kind: "picture", part, ...(description ? { alt: description } : {}) })
          }
        } else if (blip && getAttr(blip, "link")) out.push({ kind: "picture" })
      }
      if (name !== "sp") continue
      const body = findChildByLocalName(sp, "txBody")
      if (!body) continue
      const paras = childrenByLocalName(body, "p").map(p => [...p.getElementsByTagName("*")].map(e => {
        const tag = localName(e)
        return tag === "br" ? "\n" : tag === "t" ? (e.textContent ?? "").replace(/\s+/g, " ") : ""
      }).join("").replace(/ +/g, " ").trim()).filter(Boolean)
      if (!paras.length) continue
      const text = escapeLiteralTags(escapeLiteralDollar(paras.join("\n")))
      if (budget) {
        if (text.length > budget.left) { budget.left = 0; budget.shapeCut = (budget.shapeCut ?? 0) + 1; continue }
        budget.left -= text.length
      }
      out.push({ kind: "text", text })
    }
  }
  return out
}

async function drawingTargets(zip: JSZip, path: string): Promise<Map<string, string | null>> {
  return new Map((await readRels(zip, path)).map(r => [r.id, r.external ? null : resolvePart(path, r.target)]))
}

function pictureBlip(sp: Element): Element | null {
  if (localName(sp) === "pic") return [...sp.getElementsByTagName("*")].find(e => localName(e) === "blip") ?? null
  const props = findChildByLocalName(sp, "spPr")
  const fill = props && findChildByLocalName(props, "blipFill")
  return fill && findChildByLocalName(fill, "blip")
}

function pictureAlt(pic: Element): string | null {
  const nv = findChildByLocalName(pic, localName(pic) === "pic" ? "nvPicPr" : "nvSpPr")
  const c = nv && findChildByLocalName(nv, "cNvPr")
  const alt = cleanImageAlt(c?.getAttribute("descr"))
  return alt ? escapeLiteralTags(escapeLiteralDollar(alt)) : null
}
