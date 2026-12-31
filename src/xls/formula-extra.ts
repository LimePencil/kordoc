// [MS-XLS] 2.5.198.59·61·112. RgbExtra는 대응하는 Ptg 순서이며 rgce의 길이에 포함되지 않는다.
export function memoryEnd(data: Buffer, at: number): number | undefined {
  if (at + 2 > data.length) return
  const end = at + 2 + data.readUInt16LE(at) * 8
  if (end > data.length) return
  for (at += 2; at < end; at += 8) {
    if (data.readUInt16LE(at) > data.readUInt16LE(at + 2)) return
    const last = data.readUInt16LE(at + 6)
    if (last > 255 || data.readUInt16LE(at + 4) > last) return
  }
  return end
}

export function arrayLiteral(data: Buffer, at: number, errors: Record<number, string>) {
  if (at + 3 > data.length) return
  const cols = data[at] + 1, rows = data.readUInt16LE(at + 1) + 1
  at += 3
  const count = cols * rows
  if (count * 4 > data.length - at) return // 가장 짧은 SerAr는 빈 SerStr
  let text = "{"
  for (let i = 0; i < count; i++) {
    if (i) text += i % cols ? "," : ";"
    const kind = data[at++]
    if (kind === 2) {
      if (at + 3 > data.length) return
      const n = data.readUInt16LE(at), wide = data[at + 2]
      at += 3
      const end = at + n * (wide + 1)
      if (n > 255 || wide > 1 || end > data.length) return
      const s = data.toString(wide ? "utf16le" : "latin1", at, end)
      if (/[\0\ud800-\udfff]/u.test(s)) return
      text += '"' + s.replaceAll('"', '""') + '"'
      at = end
    } else {
      if (at + 8 > data.length) return
      if (kind === 1) {
        const n = data.readDoubleLE(at)
        if (!Number.isFinite(n) || Object.is(n, -0) || (n !== 0 && Math.abs(n) < 2 ** -1022)) return
        text += String(n)
      } else if (kind === 4 && data[at] <= 1) text += data[at] ? "TRUE" : "FALSE"
      else if (kind === 16 && errors[data[at]]) text += errors[data[at]]
      else if (kind !== 0) return // SerNil은 빈 원소
      at += 8
    }
  }
  return { text: text + "}", end: at }
}
