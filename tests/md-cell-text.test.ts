import { describe, it } from "node:test"
import assert from "node:assert/strict"
import { escapeGfm, gfmCellMarkdown, sanitizePua, sanitizeText } from "../src/table/md-escape.js"

describe("표 칸과 본문의 마크다운 글", () => {
  it("평문·날짜·숫자는 유지하고 표지는 한 종류만 있어도 처리한다", () => {
    for (const text of ["", "2026-12-31", "-1,234.56", "서울 영업부", "=A1+B1", "https://a.kr"]) {
      assert.equal(escapeGfm(text, true), text)
    }
    for (const c of ["~", "*", "_", "`", "|", "\\"]) {
      assert.equal(escapeGfm("합계" + c, true), "합계\\" + c)
    }
    assert.equal(escapeGfm("# 합계"), "\\# 합계")
    assert.equal(escapeGfm("# 합계", true), "# 합계")
    assert.equal(escapeGfm("&amp;", true), "\\&amp;")
    assert.equal(escapeGfm("<br>", true), "\\<br>")
    assert.equal(escapeGfm("](단위)", true), "\\](단위)")
    assert.equal(escapeGfm("[단위]: 원"), "\\[단위]: 원")
  })

  it("보호 스팬과 표 칸 줄바꿈·주소를 구별한다", () => {
    assert.equal(escapeGfm("$a*b$ ![그림](a_b) *", true), "$a*b$ ![그림](a_b) \\*")
    assert.equal(gfmCellMarkdown("금액\r\n원\r단가\n수량"), "금액<br>원<br>단가<br>수량")
    assert.equal(gfmCellMarkdown("https://a.kr/x|y | z"), "https://a.kr/x%7Cy \\| z")
  })

  it("한컴 기호와 미매핑 글자를 구분하고 소프트 하이픈을 문맥에 맞게 쓴다", () => {
    assert.equal(sanitizePua("\uF06C"), "●")
    assert.equal(sanitizePua("\u{F0289}\u{F0298}"), "⑯")
    assert.equal(sanitizePua("가\u{FFFFD}나"), "가나")
    assert.equal(sanitizePua("\uE000\u{100000}"), "\uE000\u{100000}")
    assert.equal(sanitizePua("\u00ad7"), "-7")
    assert.equal(sanitizePua("infor\u00admation"), "infor\u00admation")
  })

  it("도형 설명을 지우기 전에 NUL·미매핑 기호를 정리하고 공백을 접는다", () => {
    assert.equal(sanitizeText("표입\u0000니다."), "")
    assert.equal(sanitizeText("수식입\u{FFFFD}니다."), "")
    assert.equal(sanitizeText("\t총  매출\u00a0"), "총 매출")
    assert.equal(sanitizeText("현 장 대 응"), "현장대응")
    assert.equal(sanitizeText("년   월   일"), "년 월 일")
  })
})
