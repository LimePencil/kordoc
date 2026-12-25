/** plain 옵션 — 그림 자리 표시·링크 URL·밑줄/굵게 표기를 걷은 글 위주 Markdown */

import { describe, it } from "node:test"
import assert from "node:assert/strict"
import { toPlainMarkdown } from "../src/plain-markdown.js"

describe("toPlainMarkdown", () => {
  it("drops image placeholders and link URLs, keeps link text and structure", () => {
    const md = "# 제목\n\n본문 [기사](https://example.com/a_b) 참고.\n\n![image](image_001.png)\n\n| 칸 | <img src=\"x.png\" alt=\"image\"> |\n| --- | --- |"
    assert.equal(toPlainMarkdown(md), "# 제목\n\n본문 기사 참고.\n\n| 칸 |  |\n| --- | --- |")
  })

  it("removes underline tags and bold markers but not escaped asterisks", () => {
    assert.equal(toPlainMarkdown("**중요** <u>밑줄</u> \\*\\*별표\\*\\*"), "중요 밑줄 \\*\\*별표\\*\\*")
  })
})

it("keeps masking stars inside bare spreadsheet URLs and strips surrounding bold", async () => {
  const { parse, renderHtml } = await import("../src/index.js")
  const { inlineCell, makeXlsx } = await import("./review46-ooxml.js")
  const { makeXls, label } = await import("./review51-xls.js")
  const url = "https://example.org/q?items[]=123456******7890&year=2026"
  const rows = `<row r="1">${inlineCell("A1", url.replace("&", "&amp;"))}</row>`
  const xlsx = await makeXlsx([{ name: "S", rows }])
  const xls = makeXls([{ name: "S", records: [label(0, 0, url)] }])
  for (const bytes of [xls, xlsx]) {
    const result = await parse(bytes, { plain: true, tableFormat: "gfm" })
    if (!result.success) assert.fail(result.error)
    assert.ok(renderHtml(result.markdown).includes(`>${url.replace("&", "&amp;")}</a>`), result.markdown)
  }
  assert.equal(toPlainMarkdown(`**참조 ${url}** **끝**`), `참조 ${url} 끝`)
})

it("keeps URL masks at the end of a value and before punctuation", () => {
  const url = "https://example.org/q?고객[번호]=123456******"
  assert.equal(toPlainMarkdown(`| ${url} | 비고 |`), `| ${url} | 비고 |`)
  assert.equal(toPlainMarkdown(`${url}. **끝**`), `${url}. 끝`)
  assert.equal(toPlainMarkdown(`**참조 ${url}**. **끝**`), `참조 ${url}. 끝`)
  assert.equal(toPlainMarkdown(`**참조 ${url}.**`), `참조 ${url}.`)
})

it("closes bold URLs before adjacent prose without consuming the next bold span", () => {
  const url = "https://gov.kr/apply"
  for (const suffix of ["입니다.", "(신청)입니다.", ",콜센터로 주세요.", "here.", "—online"]) {
    assert.equal(toPlainMarkdown(`문의는 **${url}**${suffix}`), `문의는 ${url}${suffix}`)
  }
  assert.equal(toPlainMarkdown(`문의는 **공식 ${url}**또는 **신청**입니다.`), `문의는 공식 ${url}또는 신청입니다.`)
  const masked = `${url}?id=123******고객&year=2026`
  assert.equal(toPlainMarkdown(`**${masked}**here`), `${masked}here`)
  assert.equal(toPlainMarkdown(`**참조 ${masked} 확인**`), `참조 ${masked} 확인`)
  assert.equal(toPlainMarkdown(`${masked}**입니다. **끝**`), `${masked}**입니다. 끝`)
})

it("strips adjacent bold runs even when a bare URL spans their separators", async () => {
  const { parse } = await import("../src/parse.js")
  const { markdownToHwpx } = await import("../src/hwpx/generator.js")
  const { default: JSZip } = await import("jszip")
  const url = "https://gov.kr/apply"
  const help = "https://gov.kr/help"
  const lines = [`신청은 **${url}** (**온라인**)으로 하세요.`, `신청은 **${url}** , **방문** 둘 다 가능합니다.`, `참고 **${url}** / **${help}**`]
  const zip = await JSZip.loadAsync(await markdownToHwpx(lines.join("\n\n")))
  const path = "Contents/section0.xml"
  const xml = await zip.file(path)!.async("string")
  zip.file(path, xml.replace("<hp:t> (", "<hp:t>(").replace("<hp:t> , </hp:t>", "<hp:t>,</hp:t>").replace("<hp:t> / </hp:t>", "<hp:t>/</hp:t>"))
  const result = await parse(await zip.generateAsync({ type: "nodebuffer" }), { plain: true })
  if (!result.success) assert.fail(result.error)
  assert.equal(result.markdown, `신청은 ${url}(온라인)으로 하세요.\n\n신청은 ${url},방문 둘 다 가능합니다.\n\n참고 ${url}/${help}`)
})
