/** [MS-XLS] 2.5.198.17 Ftab. 인자 수가 고정이면 하나, 가변이면 최솟값과 최댓값을 적는다. */
const FUNCTIONS: Record<number, [name: string, min: number, max?: number]> = {
  0: ["COUNT", 1, 30], 1: ["IF", 2, 3], 2: ["ISNA", 1], 3: ["ISERROR", 1],
  4: ["SUM", 1, 30], 5: ["AVERAGE", 1, 30], 6: ["MIN", 1, 30], 7: ["MAX", 1, 30],
  8: ["ROW", 0, 1], 9: ["COLUMN", 0, 1], 10: ["NA", 0], 12: ["STDEV", 1, 30],
  15: ["SIN", 1], 16: ["COS", 1], 17: ["TAN", 1], 18: ["ATAN", 1], 19: ["PI", 0],
  20: ["SQRT", 1], 21: ["EXP", 1], 22: ["LN", 1], 23: ["LOG10", 1],
  24: ["ABS", 1], 25: ["INT", 1], 26: ["SIGN", 1], 27: ["ROUND", 2],
  28: ["LOOKUP", 2, 3], 29: ["INDEX", 2, 4], 30: ["REPT", 2], 31: ["MID", 3],
  32: ["LEN", 1], 33: ["VALUE", 1], 34: ["TRUE", 0], 35: ["FALSE", 0],
  36: ["AND", 1, 30], 37: ["OR", 1, 30], 38: ["NOT", 1], 39: ["MOD", 2],
  46: ["VAR", 1, 30], 48: ["TEXT", 2], 63: ["RAND", 0], 64: ["MATCH", 2, 3],
  65: ["DATE", 3], 66: ["TIME", 3], 67: ["DAY", 1], 68: ["MONTH", 1], 69: ["YEAR", 1],
  70: ["WEEKDAY", 1, 2], 71: ["HOUR", 1], 72: ["MINUTE", 1], 73: ["SECOND", 1],
  74: ["NOW", 0], 76: ["ROWS", 1], 77: ["COLUMNS", 1], 78: ["OFFSET", 3, 5],
  82: ["SEARCH", 2, 3], 101: ["HLOOKUP", 3, 4], 102: ["VLOOKUP", 3, 4], 109: ["LOG", 1, 2],
  111: ["CHAR", 1], 112: ["LOWER", 1], 113: ["UPPER", 1], 114: ["PROPER", 1],
  115: ["LEFT", 1, 2], 116: ["RIGHT", 1, 2], 117: ["EXACT", 2], 118: ["TRIM", 1],
  119: ["REPLACE", 4], 120: ["SUBSTITUTE", 3, 4], 121: ["CODE", 1], 124: ["FIND", 2, 3],
  126: ["ISERR", 1], 127: ["ISTEXT", 1], 128: ["ISNUMBER", 1], 129: ["ISBLANK", 1],
  169: ["COUNTA", 1, 30], 183: ["PRODUCT", 1, 30], 193: ["STDEVP", 1, 30],
  212: ["ROUNDUP", 2], 213: ["ROUNDDOWN", 2], 216: ["RANK", 2, 3], 221: ["TODAY", 0],
  227: ["MEDIAN", 1, 30], 228: ["SUMPRODUCT", 1, 30], 321: ["SUMSQ", 1, 30],
  325: ["LARGE", 2], 326: ["SMALL", 2], 336: ["CONCATENATE", 1, 30], 337: ["POWER", 2],
  344: ["SUBTOTAL", 2, 30], 345: ["SUMIF", 2, 3], 346: ["COUNTIF", 2],
  347: ["COUNTBLANK", 1], 359: ["HYPERLINK", 1, 2],
}

const ERRORS: Record<number, string> = {
  0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A",
}

// [MS-XLS] 2.5.198.25 PtgAdd ~ PtgNe. 우선순위가 높을수록 먼저 묶는다.
const BINARY: [symbol: string, precedence: number][] = [
  ["+", 3], ["-", 3], ["*", 4], ["/", 4], ["^", 5], ["&", 2],
  ["<", 1], ["<=", 1], ["=", 1], [">=", 1], [">", 1], ["<>", 1],
]

type Expression = {
  text: string
  precedence: number
  depth: number
  branch?: { kind: "if" | "goto"; after: number; target: number }
}

// RgceLoc·RgceArea의 ColRelU는 상대 참조도 좌표로 저장한다. 행과 열의 상대 여부만 따로 읽는다.
function address(row: number, field: number): string {
  const col = field & 0x3fff
  if (col > 255) return ""
  const letters = (col >= 26 ? String.fromCharCode(64 + Math.floor(col / 26)) : "") + String.fromCharCode(65 + col % 26)
  return (field & 0x4000 ? "" : "$") + letters + (field & 0x8000 ? "" : "$") + (row + 1)
}

function call(stack: Expression[], name: string, count: number, end: number): Expression | undefined {
  if (count > stack.length) return
  const args = stack.splice(stack.length - count)
  if (count === 1 && !args[0].text) return
  // PtgAttrIf는 첫 PtgAttrGoto 직후를, 각 PtgAttrGoto는 IF 함수 끝을 가리켜야 한다.
  if (args.some(arg => arg.branch)) {
    const first = args[0].branch
    if (name !== "IF" || first?.kind !== "if" || first.target !== args[1].branch?.after) return
    if (args.at(-1)?.branch?.after !== end - 4) return
    for (const arg of args.slice(1)) {
      if (arg.branch?.kind !== "goto" || arg.branch.target !== end) return
    }
  }
  const depth = 1 + Math.max(0, ...args.map(arg => arg.depth))
  if (depth > 8) return
  return { text: name + "(" + args.map(arg => arg.text).join(",") + ")", precedence: 8, depth }
}

/**
 * BIFF8 CellParsedFormula의 rgce만 받아 등호를 뺀 A1 수식으로 옮긴다. 수식을 계산하지 않는다.
 * [MS-XLS] 2.5.198.104 Rgce의 크기·스택·함수 중첩 한도를 적용한다.
 * 이름·다른 시트·공유 수식 등 별도 정보가 필요하거나 토큰이 불완전하면 식 전체를 생략한다.
 */
export function formulaText(tokens: Buffer): string | undefined {
  let size = tokens.length
  if (size > 1800) return
  const stack: Expression[] = []
  const literal = (text: string) => stack.push({ text, precedence: 8, depth: 0 })
  let at = 0
  while (at < tokens.length) {
    const ptg = tokens[at++]
    if (ptg >= 0x80) return
    const kind = ptg >= 0x40 ? (ptg & 0x1f) | 0x20 : ptg
    if (kind >= 0x03 && kind <= 0x0e) {
      const right = stack.pop(), left = stack.pop()
      if (!left?.text || !right?.text || left.branch || right.branch) return
      const [op, precedence] = BINARY[kind - 3]
      const a = left.precedence < precedence ? "(" + left.text + ")" : left.text
      const b = right.precedence <= precedence ? "(" + right.text + ")" : right.text
      stack.push({ text: a + op + b, precedence, depth: Math.max(left.depth, right.depth) })
    } else if (kind >= 0x12 && kind <= 0x15) {
      const arg = stack.pop()
      if (!arg?.text || arg.branch) return
      const precedence = kind === 0x15 ? 8 : kind === 0x14 ? 6 : 7
      const inner = kind === 0x15 || arg.precedence < precedence ? "(" + arg.text + ")" : arg.text
      const text = kind === 0x12 ? "+" + inner : kind === 0x13 ? "-" + inner : kind === 0x14 ? inner + "%" : inner
      stack.push({ text, precedence, depth: arg.depth })
    } else if (kind === 0x16) {
      literal("") // PtgMissArg
    } else if (kind === 0x17) {
      if (at + 2 > tokens.length) return
      const count = tokens[at++], wide = tokens[at++]
      const end = at + count * (wide ? 2 : 1)
      if (wide > 1 || end > tokens.length) return
      const s = tokens.toString(wide ? "utf16le" : "latin1", at, end)
      if (/[\0\ud800-\udfff]/u.test(s)) return
      literal('"' + s.replaceAll('"', '""') + '"')
      if (!wide) size += count
      at = end
    } else if (kind === 0x19) {
      if (at + 3 > tokens.length) return
      const attr = tokens[at++], data = tokens.readUInt16LE(at)
      at += 2
      if (attr === 0x10) {
        const sum = call(stack, "SUM", 1, at)
        if (!sum) return
        stack.push(sum)
      } else if (attr === 0x02 || attr === 0x08) {
        const arg = stack.at(-1)
        if (!arg || arg.branch) return
        const target = at + data + (attr === 0x08 ? 1 : 0)
        if (target > tokens.length) return
        arg.branch = { kind: attr === 0x02 ? "if" : "goto", after: at, target }
      } else if (attr === 0x40 || attr === 0x41) {
        if ((data & 0xff) > 6 || at === tokens.length || (attr === 0x41 && at !== 4)) return
      } else if (attr !== 0x01 || at !== 4) return
    } else if (kind === 0x1c || kind === 0x1d) {
      if (at >= tokens.length) return
      const n = tokens[at++]
      const text = kind === 0x1c ? ERRORS[n] : ["FALSE", "TRUE"][n]
      if (!text) return
      literal(text)
    } else if (kind === 0x1e) {
      if (at + 2 > tokens.length) return
      literal(String(tokens.readUInt16LE(at)))
      at += 2
    } else if (kind === 0x1f) {
      if (at + 8 > tokens.length) return
      const n = tokens.readDoubleLE(at)
      if (!Number.isFinite(n) || Object.is(n, -0) || (n !== 0 && Math.abs(n) < 2 ** -1022)) return
      literal(String(n))
      at += 8
    } else if (kind === 0x21 || kind === 0x22) {
      const variable = kind === 0x22
      if (at + (variable ? 3 : 2) > tokens.length) return
      const count = variable ? tokens[at++] : undefined
      const fn = FUNCTIONS[tokens.readUInt16LE(at)]
      at += 2
      if (!fn) return
      const [name, min, max] = fn
      if (count === undefined ? max !== undefined : max === undefined || count < min || count > max) return
      const result = call(stack, name, count ?? min, at)
      if (!result) return
      stack.push(result)
    } else if (kind === 0x24 || kind === 0x25) {
      const area = kind === 0x25
      if (at + (area ? 8 : 4) > tokens.length) return
      const firstRow = tokens.readUInt16LE(at), firstCol = tokens.readUInt16LE(at + (area ? 4 : 2))
      const first = address(firstRow, firstCol)
      if (!first) return
      if (area) {
        const lastRow = tokens.readUInt16LE(at + 2), lastCol = tokens.readUInt16LE(at + 6)
        const last = address(lastRow, lastCol)
        if (!last || lastRow < firstRow || (lastCol & 255) < (firstCol & 255)) return
        literal(first + ":" + last)
      } else literal(first)
      at += area ? 8 : 4
      size += area ? 4 : 2
    } else return
    if (size > 1800 || stack.length > 40) return
  }
  if (stack.length === 1 && stack[0].text && !stack[0].branch) return stack[0].text
}
