/**
 * XLS 그림 — [MS-XLS] 2.4.170 MsoDrawing·2.4.171 MsoDrawingGroup 과 [MS-ODRAW] 의 OfficeArt 레코드.
 *
 * - 통합 문서 그림 저장소: Globals 의 MsoDrawingGroup(0x00EB, 뒤 Continue 포함) = OfficeArtDggContainer → BStore 의 FBSE 마다 BLIP.
 *   XLS 에는 delay 스트림이 없어 BLIP 은 FBSE 안 embeddedBlip 이다([MS-ODRAW] 2.2.32)
 * - 시트 그림: 시트의 MsoDrawing(0x00EC, 뒤 Continue 포함)을 이은 것이 OfficeArtDgContainer 하나다(사이의 Obj·TxO 는 따로 오는 레코드라
 *   잇지 않는다, MSODRAWING = MsoDrawing *Continue). Obj·TxO 뒤 도형이 Continue 로 오기도 한다(`sheetDrawing`).
 *   그룹 → 도형을 그리는 차례대로 걷고, 주 속성표의 pib 또는 질감·그림 채우기의 fillBlip 으로 그림을 찾는다
 * - pib → BStore → BLIP 풀기·번호·바이트 상한은 PPT 그림(ppt/pictures.ts)과 같은 것을 쓴다
 * - 그림 설명(imageAlt): 주·제3 속성표의 wzDescription(0x0381, [MS-ODRAW] 2.3.4.3), 거르기는 다른 형식과 같은 cleanImageAlt
 */
import type { IRBlock, ParseWarning } from "../types.js"
import { bstoreBlips, newPictureStore, OFFICE_ART_DGG_CONTAINER, OFFICE_ART_FOPT, OFFICE_ART_TERTIARY_FOPT, pictureBlock, PROP_DESCRIPTION, shapePib, shapeTextProp, type PictureStore } from "../ppt/pictures.js"
import { children, MAX_DEPTH, OFFICE_ART_DG_CONTAINER, OFFICE_ART_FSP, OFFICE_ART_SP_CONTAINER, OFFICE_ART_SPGR_CONTAINER, readRecord, type PptRecord, type RecordBudget } from "../ppt/record.js"
import { OP_BOF, OP_CONTINUE, OP_EOF, type BiffRecord } from "./record.js"

const OP_MSODRAWINGGROUP = 0x00eb, OP_MSODRAWING = 0x00ec, OP_OBJ = 0x005d, OP_TXO = 0x01b6

/** [from, to) 의 opcode 레코드와 바로 뒤 Continue 들의 데이터를 이은 것. 하위 흐름(BOF…EOF, 시트 안 차트)은 건너뛴다 */
function joined(records: BiffRecord[], from: number, to: number, opcode: number): Buffer {
  const parts: Buffer[] = []
  let depth = 0, inside = false
  for (let i = from; i < to; i++) {
    const r = records[i]
    if (r.opcode === OP_BOF) { depth++; inside = false; continue }
    if (r.opcode === OP_EOF) { if (depth-- === 0) break; inside = false; continue }
    if (depth > 0) continue
    if (r.opcode === opcode) { parts.push(r.data); inside = true }
    else if (r.opcode === OP_CONTINUE && inside) parts.push(r.data)
    else inside = false
  }
  return parts.length === 1 ? parts[0] : Buffer.concat(parts)
}

/** Continue 데이터가 OfficeArt 레코드 머리로 시작하는지(recType 0xF000~0xFFFF, [MS-ODRAW] 2.1.1) */
const startsArt = (d: Buffer): boolean => d.length >= 8 && d.readUInt16LE(2) >= 0xf000

/**
 * 시트의 그리기 데이터(OfficeArtDgContainer): MsoDrawing 과 바로 뒤 Continue 를 잇는다. 도형 사이의 Obj·TxO 뒤에 다음 도형이
 * MsoDrawing 이 아니라 Continue 로 오는 파일도 있다(실파일: 첫 글상자 뒤 도형 7개가 모두 Continue, 끊으면 그릇 길이가 모자라 그림 0).
 * 그래서 Obj·TxO 뒤 Continue 는 TxO 몫(글 cchText 자, 그 뒤 서식 cbRuns 바이트, [MS-XLS] 2.4.329)을 먼저 세어 빼고,
 * 남은 것이 OfficeArt 레코드 머리로 시작하면 그리기로 잇는다. 그 밖 레코드가 오면 그리기는 끝난다. 하위 흐름(BOF…EOF)은 건너뛴다
 */
function sheetDrawing(records: BiffRecord[], from: number) {
  const parts: Buffer[] = []
  const positions: Array<{ record: number; end: number }> = []
  let end = 0
  const append = (record: number) => {
    const part = records[record].data
    parts.push(part)
    end += part.length
    positions.push({ record, end })
  }
  let depth = 0
  let mode: "out" | "in" | "between" = "out"
  let text = 0, runs = 0 // TxO 의 남은 글 자 수·서식 바이트
  for (let i = from; i < records.length; i++) {
    const r = records[i]
    if (r.opcode === OP_BOF) { depth++; if (mode === "in") mode = "between"; continue }
    if (r.opcode === OP_EOF) { if (depth-- === 0) break; continue }
    if (depth > 0) continue
    if (r.opcode === OP_MSODRAWING) { append(i); mode = "in"; text = runs = 0 }
    else if (r.opcode === OP_CONTINUE) {
      // 글 조각: 첫 바이트가 글자 폭(1 = UTF-16LE). 빈 조각도 하나로 세어 TxO 몫이 끝나게 한다
      if (text > 0) text -= Math.max(1, r.data.length && r.data[0] & 1 ? (r.data.length - 1) >> 1 : r.data.length - 1)
      else if (runs > 0) runs -= r.data.length
      else if (mode === "in" || (mode === "between" && startsArt(r.data))) { append(i); mode = "in" }
    } else if ((r.opcode === OP_OBJ || r.opcode === OP_TXO) && parts.length) {
      mode = "between"
      if (r.opcode === OP_TXO && r.data.length >= 14) { text = r.data.readUInt16LE(10); runs = text > 0 ? r.data.readUInt16LE(12) : 0 }
    } else mode = "out"
  }
  return { stream: parts.length === 1 ? parts[0] : Buffer.concat(parts), positions }
}

/** 통합 문서 그림 저장소: Globals(records[1, globalsEnd))의 MsoDrawingGroup. 없으면 빈 저장소(pib 는 모두 읽을 수 없음) */
export function workbookPictures(records: BiffRecord[], globalsEnd: number, keep: boolean, budget: RecordBudget): PictureStore {
  const stream = joined(records, 1, globalsEnd, OP_MSODRAWINGGROUP)
  const dgg = readRecord(stream, 0)
  return newPictureStore(dgg && dgg.type === OFFICE_ART_DGG_CONTAINER ? bstoreBlips(stream, dgg, null, budget) : [], keep, "xls")
}

/** 시트 하나의 그림 블록(그리는 차례대로). bofIndex 는 시트 BOF 레코드 순번, page 는 시트 순번(1부터). withAlt(imageAlt)면 그림 설명도 */
export function sheetPictureBlocks(records: BiffRecord[], bofIndex: number, store: PictureStore, page: number, warnings: ParseWarning[], budget: RecordBudget, withAlt = false) {
  const { stream, positions } = sheetDrawing(records, bofIndex + 1)
  const dg = readRecord(stream, 0)
  const out: Array<{ record: number; block: IRBlock }> = []
  let part = 0
  if (!dg && stream.length >= 8 && stream.readUInt16LE(2) === OFFICE_ART_DG_CONTAINER) {
    // 그릇 길이만큼 데이터가 없다(잘린 파일·읽지 못한 이어짐): 말없이 버리지 않는다
    warnings.push({ page, code: "PARTIAL_PARSE", message: `XLS ${page}번째 시트 그리기 레코드가 잘려 그림을 읽지 못했습니다` })
  }
  if (!dg || dg.type !== OFFICE_ART_DG_CONTAINER) return out
  const walk = (parent: PptRecord, depth: number, fills = true): void => {
    if (depth > MAX_DEPTH) return
    for (const rec of children(stream, parent, budget)) {
      if (rec.type === OFFICE_ART_SPGR_CONTAINER) walk(rec, depth + 1, fills)
      else if (rec.type === OFFICE_ART_SP_CONTAINER) {
        const picture = shapePicture(stream, children(stream, rec, budget), withAlt)
        if (rec.offset === parent.start && picture.hiddenGroup) fills = false
        const pib = picture.pib ?? (fills ? picture.fill : undefined)
        const block = pib ? pictureBlock(store, pib, page, warnings, picture.description) : null
        if (block) {
          // [MS-XLS] 2.4.170 도형 사이에 Obj·TxO와 내장 차트가 끼므로 도형 머리가 있던 BIFF 순번으로 되돌린다.
          while (positions[part].end <= rec.offset) part++
          out.push({ record: positions[part].record, block })
        }
      }
    }
  }
  walk(dg, 0)
  return out
}

/** 기존 그림(pib)을 우선한다. 그룹 첫 도형([MS-ODRAW] 2.2.16)이 숨겨졌으면 그 그룹 안의 그림 채우기도 빼고 읽는다. */
function shapePicture(stream: Buffer, kids: PptRecord[], withAlt: boolean) {
  let flags: number | undefined
  let pib: number | undefined
  let description: string | undefined
  let fillType = 0, blip = 0, opacity = 0x10000, fillFlags = 0, groupFlags = 0
  for (const rec of kids) {
    if (rec.type === OFFICE_ART_FSP && rec.end - rec.start >= 8) {
      const bits = stream.readUInt32LE(rec.start + 4)
      if (bits & 8) return { hiddenGroup: (bits & 1) !== 0 } // fDeleted
      if (rec.ver === 2 && rec.end - rec.start === 8) flags = bits
    } else if (rec.type === OFFICE_ART_FOPT) {
      pib = shapePib(stream, rec)
      if (withAlt) description ??= shapeTextProp(stream, rec, PROP_DESCRIPTION)
      const end = rec.start + rec.instance * 6
      if (rec.ver !== 3 || end > rec.end) continue
      for (let at = rec.start; at < end; at += 6) {
        const value = stream.readUInt32LE(at + 2)
        switch (stream.readUInt16LE(at)) {
          case 0x0180: fillType = value; break
          case 0x0182: opacity = value; break
          case 0x4186: blip = value; break // fillBlip, fBid=1·fComplex=0일 때만 BStore 번호
          case 0x01bf: fillFlags = value; break
          case 0x03bf: groupFlags = value; break
        }
      }
    } else if (rec.type === OFFICE_ART_TERTIARY_FOPT && withAlt) {
      description ??= shapeTextProp(stream, rec, PROP_DESCRIPTION)
    }
  }
  // [MS-ODRAW] 2.3.4.44·2.3.7.43 fHidden·fFilled 는 각각 사용 비트가 켜져야 적용한다.
  const hidden = (groupFlags & 0x20002) === 0x20002
  const filled = (fillFlags & 0x100010) !== 0x100000 && opacity > 0 && opacity <= 0x10000
  // 2.4.11 질감·그림만 낸다. 무늬 채우기(1)의 작은 비트맵은 무늬 조각이다.
  const fill = flags !== undefined && !hidden && filled && (fillType === 2 || fillType === 3) ? blip : 0
  return { pib, fill, description, hiddenGroup: hidden && flags !== undefined && (flags & 1) !== 0 }
}
