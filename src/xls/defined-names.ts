// [MS-XLS] 2.5.290 XLNameUnicodeString. BIFF8의 마지막 칸은 IV65536이다.
function validName(name: string): boolean {
  if (!/^[\p{L}_\\][\p{L}\p{M}\p{Nd}_\\.?\u061f]*$/u.test(name) || /^(true|false)$/i.test(name)) return false
  const a1 = /^(?:[a-z]|[a-h][a-z]|i[a-v])(\d+)$/i.exec(name)
  if (a1 && +a1[1] >= 1 && +a1[1] <= 65536) return false
  const rc = /^r(\d+)c(\d+)$/i.exec(name) ?? /^c(\d+)r(\d+)$/i.exec(name)
  if (!rc) return true
  const row = /^r/i.test(name) ? +rc[1] : +rc[2]
  const col = /^r/i.test(name) ? +rc[2] : +rc[1]
  return row < 1 || row > 65536 || col < 1 || col > 256
}

type Name = { name: string; callable: boolean | "IFERROR" }
export type DefinedName = (index: number) => Name | undefined

export class DefinedNames {
  private readonly entries = new Map<number, Name & { sheet: number }>()
  private readonly scopes = new Map<string, number>()

  // [MS-XLS] 2.4.150 Lbl. 이름만 읽고 정의식과 그 뒤의 부가 데이터는 평가하지 않는다.
  add(index: number, data: Buffer): void {
    if (data.length < 15 || !data[3] || data[14] > 1 || data[2]) return
    const flags = data.readUInt16LE(0)
    const end = 15 + data[3] * (data[14] + 1)
    const cce = data.readUInt16LE(4)
    const sheet = data.readUInt16LE(8)
    // Ftab 0x00FF의 함수 인자는 정의식이 없는 통합 문서 함수 선언만 허용한다.
    const callable = flags === 0x0e || flags === 0x0b
    if (callable) {
      if (sheet || cce || end !== data.length) return
    } else if ((flags & 0x2e) || !cce || cce > 1800 || end + cce > data.length) return
    const name = data.toString(data[14] ? "utf16le" : "latin1", 15, end)
    if (!validName(name)) return
    if (flags === 0x0b && !/^_xlfn\.[a-z][a-z0-9.]*$/i.test(name)) return
    const key = sheet + ":" + name.toUpperCase()
    const prev = this.scopes.get(key)
    if (prev !== undefined) {
      this.entries.delete(prev)
      return
    }
    this.scopes.set(key, index)
    const ifError = flags === 0x0b && name === "_xlfn.IFERROR"
    this.entries.set(index, { name, sheet, callable: ifError ? "IFERROR" : callable })
  }

  get size() { return this.entries.size }

  forSheet(page: number, sheets?: ReadonlyMap<number, string>): DefinedName | undefined {
    if (!this.size) return
    return index => {
      const entry = this.entries.get(index)
      if (!entry) return
      const { name, sheet } = entry
      // 현재 시트에 같은 이름이 있으면 파일명 없이 통합 문서 이름을 구별할 수 없다.
      if (!sheet) return this.scopes.has(page + ":" + name.toUpperCase()) ? undefined : entry
      const prefix = sheets?.get(sheet)
      if (prefix) return sheet === page ? entry : { name: prefix + name, callable: false }
    }
  }
}
