import { test } from "node:test"
import assert from "node:assert/strict"
import JSZip from "jszip"
import { parse } from "../src/index.js"
import { REL, RELS } from "./review63k-ooxml-fixtures.js"

const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const TYPES = "application/vnd.openxmlformats-officedocument.spreadsheetml"
const linkRels = "xl/externalLinks/_rels/externalLink1.xml.rels"

// 기본 파트 5개와 외부 참조마다 본체·관계 한 쌍. 디렉터리 엔트리는 만들지 않는다.
function workbook(links: number, extras = 0): JSZip {
  const zip = new JSZip()
  const add = (path: string, xml: string) => zip.file(path, xml, { createFolders: false })
  let refs = "", overrides = "", rels = ""
  for (let i = 1; i <= links; i++) {
    const part = `externalLinks/externalLink${i}.xml`
    refs += `<externalReference r:id="link${i}"/>`
    overrides += `<Override PartName="/xl/${part}" ContentType="${TYPES}.externalLink+xml"/>`
    rels += `<Relationship Id="link${i}" Type="${REL}/externalLink" Target="${part}"/>`
    add(`xl/${part}`, `<externalLink xmlns="${NS}" xmlns:r="${REL}"><externalBook r:id="book"/></externalLink>`)
    add(`xl/externalLinks/_rels/externalLink${i}.xml.rels`, RELS(`<Relationship Id="book" Type="${REL}/externalLinkPath" Target="file:///data/${i}.xlsx" TargetMode="External"/>`))
  }
  add("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="${TYPES}.sheet.main+xml"/>
    <Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPES}.worksheet+xml"/>${overrides}</Types>`)
  add("_rels/.rels", RELS(`<Relationship Id="doc" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`))
  add("xl/workbook.xml", `<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets><sheet name="자료" sheetId="1" r:id="sheet"/></sheets>
    ${refs && `<externalReferences>${refs}</externalReferences>`}</workbook>`)
  add("xl/_rels/workbook.xml.rels", RELS(`<Relationship Id="sheet" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>${rels}`))
  add("xl/worksheets/sheet1.xml", `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>집계액</t></is></c><c r="B1"><v>725</v></c></row></sheetData></worksheet>`)
  for (let i = 0; i < extras; i++) add(`extra${i}.xml`, "<extra/>")
  return zip
}

test("XLSX 외부 참조 관계 495개를 제외하고 정확히 500개면 시트의 값을 읽는다", async () => {
  const result = await parse(await workbook(495).generateAsync({ type: "nodebuffer" }))
  assert.ok(result.success, result.error)
  assert.equal(result.fileType, "xlsx")
  assert.match(result.markdown, /집계액/)
  assert.match(result.markdown, /725/)
})

async function expectLimit(zip: JSZip) {
  const result = await parse(await zip.generateAsync({ type: "nodebuffer" }))
  assert.equal(result.success, false)
  assert.equal(result.code, "ZIP_BOMB")
}

test("XLSX 일반 엔트리 501개는 외부 참조 관계 파일 유무와 무관하게 거부한다", async () => {
  await expectLimit(workbook(0, 496))
  await expectLimit(workbook(1, 495))
})

test("XLSX 번호가 다르거나 경로를 정리해야 짝이 되는 관계 파일은 한도에 센다", async () => {
  for (const name of ["externalLink2.xml.rels", "./externalLink1.xml.rels"]) {
    const zip = workbook(1, 494)
    zip.remove(linkRels)
    zip.file(`xl/externalLinks/_rels/${name}`, RELS(""), { createFolders: false })
    await expectLimit(zip)
  }
})
