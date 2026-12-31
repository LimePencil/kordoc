// 원문에서 바로 붙은 상위·하위 서로게이트만 한 쌍으로 읽는다. _x005F_로 인용한 글은 다시 해석하지 않는다.
const ESCAPE = /_x([Dd][89AaBb][0-9A-Fa-f]{2})__x([Dd][C-Fc-f][0-9A-Fa-f]{2})_|_x([0-9A-Fa-f]{4})_/g

/**
 * 엑셀 글(ECMA-376 ST_Xstring)의 _xHHHH_ 이스케이프를 푼다: 줄바꿈이 "_x000D_" 글자로, 원문 글자 "_x000D_" 는 "_x005F_x000D_" 로 저장된다.
 */
export function decodeXstring(text: string, preserveControls = false): string {
  if (!text.includes("_x")) return text
  const decoded = text.replace(ESCAPE, (raw, high: string, low: string, hex: string) => {
    if (high) return String.fromCharCode(parseInt(high, 16), parseInt(low, 16))
    const code = parseInt(hex, 16)
    if (code >= 0xd800 && code <= 0xdfff) return raw
    return preserveControls || code >= 32 || code === 9 || code === 10 || code === 13 ? String.fromCharCode(code) : ""
  })
  return preserveControls ? decoded : decoded.replace(/\r\n?/g, "\n")
}
