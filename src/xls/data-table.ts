import { a1 } from "./formula-text.js"

// [MS-XLS] 2.4.319 Table
// https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/2e33c7ad-8a8a-4abc-b36f-01c682ad2eb9
export function dataTable(data: Buffer, row: number, col: number) {
  // 일부 파일은 고정 길이 필드 뒤에 0 두 바이트를 덧붙인다.
  if (data.length !== 16 && !(data.length === 18 && data.readUInt16LE(16) === 0)) return
  const r1 = data.readUInt16LE(0), r2 = data.readUInt16LE(2), c1 = data[4], c2 = data[5]
  if (!r1 || !c1 || r1 !== row || c1 !== col || r2 < r1 || c2 < c1) return
  const flags = data[6], two = !!(flags & 8)
  function input(offset: number, deleted: boolean): string | undefined {
    const r = data.readUInt16LE(offset), c = data.readUInt16LE(offset + 2)
    if (deleted) return r === 65535 && c === 65535 ? "#REF!" : undefined
    if (c > 255) return
    // 입력 칸은 머리 행·열까지 합친 표 밖에 둔다. 한 변수일 때만 왼쪽 위 모서리도 허용한다.
    if (r >= r1 - 1 && r <= r2 && c >= c1 - 1 && c <= c2 && (two || r !== r1 - 1 || c !== c1 - 1)) return
    return a1(r, c)
  }
  const first = input(8, !!(flags & 16))
  if (!first) return
  const second = two ? input(12, !!(flags & 32)) : ""
  if (second === undefined) return
  const text = two || (flags & 4) ? `TABLE(${first},${second})` : `TABLE(,${first})`
  return { r1, r2, c1, c2, text, count: (r2 - r1 + 1) * (c2 - c1 + 1) }
}
