import { OP_CONTINUE, type BiffRecord } from "./record.js"

type LocalBook = { kind: "self"; hasExternNames: boolean }
type ExternalBook = { kind: "book"; index: number; sheets: string[] }
type Source = ExternalBook | { kind: "addin" } | { kind: "dde"; index: number }
type LinkedName = { kind: "function" | "item"; text: string }
type Names = (LinkedName | undefined)[]
export type FormulaSheets = ReadonlyMap<number, string> & {
  linkedNames?: ReadonlyMap<number, Names>
  selfNames?: ReadonlySet<number>
}

export function validSheetName(name: string): boolean {
  return !!name && name.length <= 31 && !/^'|'$|[\u0000-\u001f\ud800-\udfff\\/:?*[\]]/u.test(name)
}

// [MS-XLS] SupBook. virtPath는 길이만 읽어 건너뛰고 rgst의 시트 이름만 쓴다.
function externalSheets(data: Buffer, count: number, pathLength: number): string[] | undefined {
  if (data.length < 5 || data[4] > 1 || count > 0x8000) return
  let at = 5 + pathLength * (1 + data[4])
  if (at + 4 * count > data.length) return
  if (pathLength === 1 && (data[4] ? data.readUInt16LE(5) : data[5]) <= 32) return
  const names: string[] = []
  const seen = new Set<string>()
  for (let i = 0; i < count; i++) {
    if (at + 3 > data.length) return
    const length = data.readUInt16LE(at), wide = data[at + 2]
    at += 3
    const end = at + length * (1 + wide)
    if (wide > 1 || length > 31 || end > data.length) return
    const name = data.toString(wide ? "utf16le" : "latin1", at, end)
    const key = name.toUpperCase()
    if (!validSheetName(name) || seen.has(key)) return
    seen.add(key)
    names.push(name.replaceAll("'", "''"))
    at = end
  }
  if (at === data.length) return names
}

// [MS-XLS] VirtualPath의 ole-link는 두 문자열을 0x0003으로 구분한다.
function ddeSource(data: Buffer, count: number): boolean {
  const width = 1 + data[4]
  if (width > 2 || 5 + count * width !== data.length) return false
  let separator = false
  for (let i = 0; i < count; i++) {
    const code = width === 1 ? data[5 + i] : data.readUInt16LE(5 + 2 * i)
    if (code === 3 && !separator && i && i < count - 1) separator = true
    else if (code < 32) return false
  }
  return separator
}

// [MS-XLS] ExternName. DDE 항목은 서버·주제 없이 정적인 참조만 남긴다.
function linkedName(data: Buffer, source: Source): LinkedName | undefined {
  if (data.length < 9 || !data[6] || data[7] > 1) return
  const end = 8 + data[6] * (1 + data[7])
  if (end > data.length) return
  const name = data.toString(data[7] ? "utf16le" : "latin1", 8, end)
  const flags = data.readUInt16LE(0)
  if (source.kind === "dde") {
    if (flags & 0x8019 || data.readUInt32LE(2) || end !== data.length || !/^[\p{L}\p{N}_.,']+$/u.test(name)) return
    return { kind: "item", text: "'[" + source.index + "]'!'" + name.replaceAll("'", "''") + "'" }
  }
  if (flags || data.readUInt16LE(4) || !/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name)) return
  if (end + 2 > data.length || end + 2 + data.readUInt16LE(end) !== data.length) return
  const scope = data.readUInt16LE(2)
  if (source.kind === "addin") return scope ? undefined : { kind: "function", text: name }
  if (scope > source.sheets.length) return
  // ExtNameParsedFormula의 ExtPtgRef3D·ExtPtgArea3D는 XTI 대신 시트 번호 두 개를 갖는다.
  const size = data.readUInt16LE(end)
  if (size) {
    const type = data[end + 2]
    if (!((type === 0x3a && size === 9) || (type === 0x3b && size === 13))) return
    const first = data.readInt16LE(end + 3), last = data.readInt16LE(end + 5)
    if (first < 0 || last < first || last >= source.sheets.length) return
  }
  const sheet = scope ? source.sheets[scope - 1] : ""
  return { kind: size ? "item" : "function", text: "'[" + source.index + "]" + sheet + "'!" + name }
}

// [MS-XLS] ExternSheet의 XTI는 SupBook을 0부터 센다. 외부 문서 번호는 외부 문서와 데이터 원본끼리만 1부터 센다.
export function formulaSheets(
  records: BiffRecord[],
  end: number,
  localSheets: ReadonlyMap<number, string> | undefined,
  sheetCount: number,
): FormulaSheets | undefined {
  let table: Buffer | undefined
  let book = -1, external = 0
  const books = new Map<number, LocalBook | ExternalBook>()
  const bookNames = new Map<number, Names>()
  for (let i = 1; i < end; i++) {
    const { opcode, data } = records[i]
    if (opcode === 0x0017) {
      if (table || data.length < 2 || data.length !== 2 + data.readUInt16LE(0) * 6 || records[i + 1]?.opcode === OP_CONTINUE) return
      table = data
    } else if (opcode === 0x01ae) {
      if (table || ++book > 0xffff) return
      if (data.length < 4 || records[i + 1]?.opcode === OP_CONTINUE) continue
      const count = data.readUInt16LE(0), type = data.readUInt16LE(2)
      let source: Source | undefined
      if (type === 0x0401 && data.length === 4) {
        books.set(book, { kind: "self", hasExternNames: records[i + 1]?.opcode === 0x0023 })
      } else if (type === 0x3a01 && count === 1 && data.length === 4) {
        source = { kind: "addin" }
      } else if (type >= 1 && type <= 255) {
        if (count) {
          const sheets = externalSheets(data, count, type)
          if (sheets) {
            source = { kind: "book", index: ++external, sheets }
            books.set(book, source)
          }
        } else if (ddeSource(data, type)) source = { kind: "dde", index: ++external }
      }
      if (source && records[i + 1]?.opcode === 0x0023) {
        const names: Names = []
        while (i + 1 < end && records[i + 1].opcode === 0x0023) {
          const name = records[++i]
          names.push(records[i + 1]?.opcode === OP_CONTINUE ? undefined : linkedName(name.data, source))
        }
        bookNames.set(book, names)
      }
    }
  }
  if (!table) return
  const sheets = new Map<number, string>()
  const linkedNames = new Map<number, Names>()
  const selfNames = new Set<number>()
  const completeDirectory = localSheets?.size === sheetCount
  // 연속한 선택 구간의 시작을 미리 구해 긴 구간이 여러 번 나와도 한 번만 훑는다.
  const starts = new Map<number, number>()
  if (localSheets) for (const page of localSheets.keys()) starts.set(page, starts.get(page - 1) ?? page)
  for (let at = 2; at < table.length; at += 6) {
    const ixti = (at - 2) / 6
    const id = table.readUInt16LE(at), first = table.readInt16LE(at + 2), last = table.readInt16LE(at + 4)
    const source = books.get(id)
    if (first === -2 && last === -2) {
      const names = bookNames.get(id)
      if (names) linkedNames.set(ixti, names)
      else if (source?.kind === "self" && !source.hasExternNames) selfNames.add(ixti)
    }
    // XTI의 -1은 찾을 수 없는 시트다. 양 끝이 같으면 남아 있는 셀 좌표를 보존한다.
    const missingLocalSheet = first === -1 || (completeDirectory && first >= sheetCount)
    if (source?.kind === "self" && first === last && missingLocalSheet) {
      sheets.set(ixti, "#REF!")
      continue
    }
    if (!source || first < 0 || last < 0) continue
    if (source.kind === "self") {
      const a = localSheets?.get(first + 1), b = localSheets?.get(last + 1)
      if (!a || !b || starts.get(first + 1) !== starts.get(last + 1)) continue
      sheets.set(ixti, first === last ? a : a.slice(0, -2) + ":" + b.slice(1))
    } else {
      if (Math.max(first, last) >= source.sheets.length) continue
      const name = source.sheets[first] + (first === last ? "" : ":" + source.sheets[last])
      sheets.set(ixti, "'[" + source.index + "]" + name + "'!")
    }
  }
  if (linkedNames.size || selfNames.size) return Object.assign(sheets, { linkedNames, selfNames })
  return sheets.size ? sheets : undefined
}
