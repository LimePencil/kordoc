import type { FormulaSheets } from "./formula-links.js"
import type { DefinedName } from "./defined-names.js"
import { arrayLiteral, memoryEnd } from "./formula-extra.js"

/** [MS-XLS] 2.5.198.17 Ftab. 인자 수가 고정이면 하나, 가변이면 최솟값과 최댓값을 적는다. */
const FUNCTIONS: Record<number, [name: string, min: number, max?: number]> = {
  0: ["COUNT", 1, 30], 1: ["IF", 2, 3], 2: ["ISNA", 1], 3: ["ISERROR", 1],
  4: ["SUM", 1, 30], 5: ["AVERAGE", 1, 30], 6: ["MIN", 1, 30], 7: ["MAX", 1, 30],
  8: ["ROW", 0, 1], 9: ["COLUMN", 0, 1], 10: ["NA", 0], 11: ["NPV", 2, 30], 12: ["STDEV", 1, 30],
  13: ["DOLLAR", 1, 2], 14: ["FIXED", 1, 3],
  15: ["SIN", 1], 16: ["COS", 1], 17: ["TAN", 1], 18: ["ATAN", 1], 19: ["PI", 0],
  20: ["SQRT", 1], 21: ["EXP", 1], 22: ["LN", 1], 23: ["LOG10", 1],
  24: ["ABS", 1], 25: ["INT", 1], 26: ["SIGN", 1], 27: ["ROUND", 2],
  28: ["LOOKUP", 2, 3], 29: ["INDEX", 2, 4], 30: ["REPT", 2], 31: ["MID", 3],
  32: ["LEN", 1], 33: ["VALUE", 1], 34: ["TRUE", 0], 35: ["FALSE", 0],
  36: ["AND", 1, 30], 37: ["OR", 1, 30], 38: ["NOT", 1], 39: ["MOD", 2],
  40: ["DCOUNT", 3], 41: ["DSUM", 3], 42: ["DAVERAGE", 3], 43: ["DMIN", 3], 44: ["DMAX", 3],
  45: ["DSTDEV", 3], 46: ["VAR", 1, 30], 47: ["DVAR", 3], 48: ["TEXT", 2], 49: ["LINEST", 1, 4],
  50: ["TREND", 1, 4], 51: ["LOGEST", 1, 4], 52: ["GROWTH", 1, 4],
  56: ["PV", 3, 5], 57: ["FV", 3, 5], 58: ["NPER", 3, 5], 59: ["PMT", 3, 5], 60: ["RATE", 3, 6],
  61: ["MIRR", 3], 62: ["IRR", 1, 2], 63: ["RAND", 0], 64: ["MATCH", 2, 3],
  65: ["DATE", 3], 66: ["TIME", 3], 67: ["DAY", 1], 68: ["MONTH", 1], 69: ["YEAR", 1],
  70: ["WEEKDAY", 1, 2], 71: ["HOUR", 1], 72: ["MINUTE", 1], 73: ["SECOND", 1],
  74: ["NOW", 0], 75: ["AREAS", 1], 76: ["ROWS", 1], 77: ["COLUMNS", 1], 78: ["OFFSET", 3, 5],
  82: ["SEARCH", 2, 3], 83: ["TRANSPOSE", 1], 86: ["TYPE", 1], 97: ["ATAN2", 2], 98: ["ASIN", 1],
  99: ["ACOS", 1], 100: ["CHOOSE", 2, 30],
  101: ["HLOOKUP", 3, 4], 102: ["VLOOKUP", 3, 4], 105: ["ISREF", 1], 109: ["LOG", 1, 2],
  111: ["CHAR", 1], 112: ["LOWER", 1], 113: ["UPPER", 1], 114: ["PROPER", 1],
  115: ["LEFT", 1, 2], 116: ["RIGHT", 1, 2], 117: ["EXACT", 2], 118: ["TRIM", 1],
  119: ["REPLACE", 4], 120: ["SUBSTITUTE", 3, 4], 121: ["CODE", 1], 124: ["FIND", 2, 3],
  125: ["CELL", 1, 2],
  126: ["ISERR", 1], 127: ["ISTEXT", 1], 128: ["ISNUMBER", 1], 129: ["ISBLANK", 1], 130: ["T", 1],
  131: ["N", 1],
  140: ["DATEVALUE", 1], 141: ["TIMEVALUE", 1], 142: ["SLN", 3], 143: ["SYD", 4], 144: ["DDB", 4, 5],
  148: ["INDIRECT", 1, 2],
  162: ["CLEAN", 1], 163: ["MDETERM", 1], 164: ["MINVERSE", 1], 165: ["MMULT", 2],
  167: ["IPMT", 4, 6], 168: ["PPMT", 4, 6],
  169: ["COUNTA", 1, 30], 183: ["PRODUCT", 1, 30], 184: ["FACT", 1], 189: ["DPRODUCT", 3],
  190: ["ISNONTEXT", 1],
  193: ["STDEVP", 1, 30], 194: ["VARP", 1, 30], 195: ["DSTDEVP", 3], 196: ["DVARP", 3],
  197: ["TRUNC", 1, 2], 198: ["ISLOGICAL", 1], 199: ["DCOUNTA", 3], 204: ["USDOLLAR", 1, 2],
  205: ["FINDB", 2, 3], 206: ["SEARCHB", 2, 3], 207: ["REPLACEB", 4], 208: ["LEFTB", 1, 2],
  209: ["RIGHTB", 1, 2], 210: ["MIDB", 3], 211: ["LENB", 1],
  212: ["ROUNDUP", 2], 213: ["ROUNDDOWN", 2], 214: ["ASC", 1], 215: ["DBCS", 1], 216: ["RANK", 2, 3],
  219: ["ADDRESS", 2, 5], 220: ["DAYS360", 2, 3], 221: ["TODAY", 0], 222: ["VDB", 5, 7],
  227: ["MEDIAN", 1, 30], 228: ["SUMPRODUCT", 1, 30], 229: ["SINH", 1], 230: ["COSH", 1],
  231: ["TANH", 1], 232: ["ASINH", 1], 233: ["ACOSH", 1], 234: ["ATANH", 1], 235: ["DGET", 3],
  244: ["INFO", 1], 247: ["DB", 4, 5], 252: ["FREQUENCY", 2], 261: ["ERROR.TYPE", 1],
  269: ["AVEDEV", 1, 30], 270: ["BETADIST", 3, 5], 271: ["GAMMALN", 1], 272: ["BETAINV", 3, 5],
  273: ["BINOMDIST", 4], 274: ["CHIDIST", 2], 275: ["CHIINV", 2], 276: ["COMBIN", 2],
  277: ["CONFIDENCE", 3], 278: ["CRITBINOM", 3], 279: ["EVEN", 1], 280: ["EXPONDIST", 3],
  281: ["FDIST", 3], 282: ["FINV", 3], 283: ["FISHER", 1], 284: ["FISHERINV", 1], 285: ["FLOOR", 2],
  286: ["GAMMADIST", 4], 287: ["GAMMAINV", 3], 288: ["CEILING", 2], 289: ["HYPGEOMDIST", 4],
  290: ["LOGNORMDIST", 3], 291: ["LOGINV", 3], 292: ["NEGBINOMDIST", 3], 293: ["NORMDIST", 4],
  294: ["NORMSDIST", 1], 295: ["NORMINV", 3], 296: ["NORMSINV", 1], 297: ["STANDARDIZE", 3],
  298: ["ODD", 1], 299: ["PERMUT", 2], 300: ["POISSON", 3], 301: ["TDIST", 3], 302: ["WEIBULL", 4],
  303: ["SUMXMY2", 2], 304: ["SUMX2MY2", 2], 305: ["SUMX2PY2", 2], 306: ["CHITEST", 2],
  307: ["CORREL", 2], 308: ["COVAR", 2], 309: ["FORECAST", 3], 310: ["FTEST", 2],
  311: ["INTERCEPT", 2], 312: ["PEARSON", 2], 313: ["RSQ", 2], 314: ["STEYX", 2], 315: ["SLOPE", 2],
  316: ["TTEST", 4], 317: ["PROB", 3, 4], 318: ["DEVSQ", 1, 30], 319: ["GEOMEAN", 1, 30],
  320: ["HARMEAN", 1, 30], 321: ["SUMSQ", 1, 30], 322: ["KURT", 1, 30], 323: ["SKEW", 1, 30],
  324: ["ZTEST", 2, 3], 325: ["LARGE", 2], 326: ["SMALL", 2],
  327: ["QUARTILE", 2], 328: ["PERCENTILE", 2],
  329: ["PERCENTRANK", 2, 3], 330: ["MODE", 1, 30], 331: ["TRIMMEAN", 2], 332: ["TINV", 2],
  336: ["CONCATENATE", 1, 30], 337: ["POWER", 2], 342: ["RADIANS", 1], 343: ["DEGREES", 1],
  344: ["SUBTOTAL", 2, 30], 345: ["SUMIF", 2, 3], 346: ["COUNTIF", 2],
  347: ["COUNTBLANK", 1], 350: ["ISPMT", 4], 351: ["DATEDIF", 3], 352: ["DATESTRING", 1],
  353: ["NUMBERSTRING", 2], 354: ["ROMAN", 1, 2], 358: ["GETPIVOTDATA", 2, 30],
  359: ["HYPERLINK", 1, 2], 360: ["PHONETIC", 1], 361: ["AVERAGEA", 1, 30], 362: ["MAXA", 1, 30],
  363: ["MINA", 1, 30], 364: ["STDEVPA", 1, 30], 365: ["VARPA", 1, 30], 366: ["STDEVA", 1, 30],
  367: ["VARA", 1, 30], 368: ["BAHTTEXT", 1], 369: ["THAIDAYOFWEEK", 1], 370: ["THAIDIGIT", 1],
  371: ["THAIMONTHOFYEAR", 1], 372: ["THAINUMSOUND", 1], 373: ["THAINUMSTRING", 1],
  374: ["THAISTRINGLENGTH", 1], 375: ["ISTHAIDIGIT", 1], 376: ["ROUNDBAHTDOWN", 1],
  377: ["ROUNDBAHTUP", 1], 378: ["THAIYEAR", 1], 379: ["RTD", 3, 30],
}

// [MS-XLS] 2.5.198.17 Ftab·2.5.198.4 Cetab.
const LEGACY_FUNCTIONS: typeof FUNCTIONS = {
  55: ["RETURN", 0, 1], 84: ["ERROR", 0, 2], 88: ["SET.NAME", 1, 2], 93: ["DOCUMENTS", 0, 2],
  108: ["SET.VALUE", 2], 166: ["FILES", 0, 2], 186: ["GET.WORKSPACE", 1],
  188: ["GET.DOCUMENT", 1, 2], 262: ["APP.TITLE", 0, 1],
}

// PtgFuncVar의 fCeFunc 비트가 켜진 경우. 인자가 없는 명령도 PtgFuncVar로만 저장한다.
const COMMANDS: typeof FUNCTIONS = {
  0x0005: ["SAVE.AS", 0, 7], 0x0011: ["RUN", 0, 2], 0x001c: ["PROTECT.DOCUMENT", 0, 7],
  0x0069: ["ACTIVATE.PREV", 0, 1], 0x0076: ["ALERT", 0, 3], 0x0077: ["NEW", 0, 3],
  0x007a: ["MESSAGE", 0, 2], 0x0090: ["FILE.CLOSE", 0, 2], 0x0094: ["ON.TIME", 0, 4],
  0x011b: ["WORKBOOK.COPY", 0, 3], 0x0162: ["WORKBOOK.INSERT", 0, 1],
  0x017f: ["WORKBOOK.HIDE", 0, 2], 0x0182: ["WORKBOOK.NAME", 0, 2],
  0x019e: ["WORKBOOK.PREV", 0, 0], 0x01d7: ["ON.SHEET", 0, 3],
}

// 매크로 시트의 표시 전용 목록. Cetab은 PtgFuncVar의 fCeFunc 비트를 포함한 번호로 구별한다.
const MACRO_TEXT: typeof FUNCTIONS = {
  53: ["GOTO", 1], 55: LEGACY_FUNCTIONS[55], 79: ["ABSREF", 2], 84: LEGACY_FUNCTIONS[84], 238: ["LAST.ERROR", 0],
  0x800d: ["WINDOW.SIZE", 0, 3], 0x8011: ["RUN", 1, 1], 0x802b: ["ALIGNMENT", 0, 10], 0x802d: ["BORDER", 0, 27],
  0x802f: ["COLUMN.WIDTH", 0, 5], 0x8054: ["PATTERNS", 0, 13], 0x806d: ["SELECT", 0, 2],
  0x806e: ["DELETE.NAME", 0, 1], 0x807f: ["ROW.HEIGHT", 0, 4], 0x8096: ["FORMAT.FONT", 0, 15],
  0x80a3: ["WINDOW.RESTORE", 0, 1], 0x80a4: ["WINDOW.MAXIMIZE", 0, 1], 0x80df: ["EDIT.COLOR", 0, 4],
  0x8123: ["WORKBOOK.SELECT", 0, 3], 0x817f: COMMANDS[0x017f],
}

const ERRORS: Record<number, string> = {
  0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A",
}

// [MS-XLS] 2.5.198.25 PtgAdd ~ PtgRange. 우선순위가 높을수록 먼저 묶는다.
// 합집합은 값 연산에 쓰일 때도 괄호를 쳐야 상위 함수가 쉼표를 인자 구분자로 읽지 않는다.
const UNION = 0
const RANGE = 10
const BINARY: [symbol: string, precedence: number][] = [
  ["+", 3], ["-", 3], ["*", 4], ["/", 4], ["^", 5], ["&", 2],
  ["<", 1], ["<=", 1], ["=", 1], [">=", 1], [">", 1], ["<>", 1],
  [" ", 9], [",", UNION], [":", RANGE],
]

type Expression = {
  text: string
  precedence: number
  depth: number
  callable?: boolean | "IFERROR"
  unbound?: boolean
  source?: "area" | "string"
  ref?: boolean
  branch?: { kind: "choose"; ends: number[] } | { kind: "if" | "goto" | "nxlGoto"; after: number; target: number }
}

type MemoryFrame = {
  end: number
  base: number
  prior?: Expression
  functions: boolean
  parent?: MemoryFrame
}

type Position = { row: number; col: number }

export function a1(row: number, col: number, flags = 0xc000): string {
  const letters = (col >= 26 ? String.fromCharCode(64 + Math.floor(col / 26)) : "") + String.fromCharCode(65 + col % 26)
  return (flags & 0x4000 ? "" : "$") + letters + (flags & 0x8000 ? "" : "$") + (row + 1)
}

// [MS-XLS] 2.5.198.106·111. RefN·AreaN만 상대 축을 오프셋으로 저장한다.
function address(row: number, field: number, origin?: Position) {
  let col = field & 0x3fff
  if (origin && (field & 0x8000)) row = (row + origin.row) & 0xffff
  if (origin && (field & 0x4000)) {
    const offset = col >= 0x2000 ? col - 0x4000 : col
    if (Math.abs(offset) > 255) return
    col = (origin.col + offset) & 0xff
  }
  if (col > 255) return
  return { row, col, text: a1(row, col, field) }
}

function call(stack: Expression[], name: string | undefined, count: number, end: number): Expression | undefined {
  if (count > stack.length) return
  const args = stack.splice(stack.length - count)
  // PtgAttrIf는 첫 PtgAttrGoto 직후를, 각 PtgAttrGoto는 IF 함수 끝을 가리켜야 한다.
  if (args.some(arg => arg.branch)) {
    const first = args[0].branch
    if (first?.kind === "choose") {
      if (name !== "CHOOSE" || count !== first.ends.length + 1) return
      // 오프셋의 기준은 rgOffset 첫 바이트 또는 표 직후다. 모든 분기가 같은 기준이어야 한다.
      const delta = end - 4 - first.ends[count - 2]
      if (delta !== 0 && delta !== count * 2) return
      for (let i = 1; i < count; i++) {
        const jump = args[i].branch
        if (jump?.kind !== "goto" || jump.after !== first.ends[i - 1] + delta || jump.target !== end) return
      }
    } else {
      if (name !== "IF" || count < 2 || first?.kind !== "if") return
      const second = args[1].branch
      if (second?.kind === "choose" || first.target !== second?.after) return
      const last = args.at(-1)?.branch
      if (last?.kind === "choose" || last?.after !== end - 4) return
      const jump = second?.kind
      if (jump !== "goto" && (jump !== "nxlGoto" || count !== 3 || !args[0].text)) return
      for (const arg of args.slice(1)) {
        if (arg.branch?.kind !== jump || arg.branch.target !== end) return
      }
    }
  }
  // Ftab 0x00FF의 첫 인자는 Lbl 또는 ExternName에서 확인한 함수 이름이다.
  if (name === undefined) {
    const fn = args.shift()
    if (!fn || (!fn.callable && !fn.unbound) || (fn.callable === "IFERROR" && args.length !== 2)) return
    name = fn.text
  }
  if ((args.length === 1 && !args[0].text) || args.some(arg => arg.callable)) return
  const depth = 1 + Math.max(0, ...args.map(arg => arg.depth))
  if (depth > 8) return
  const list = args.map(arg => arg.precedence === UNION ? "(" + arg.text + ")" : arg.text)
  return { text: name + "(" + list.join(",") + ")", precedence: 11, depth }
}

/**
 * [MS-XLS] 2.5.198.104 Rgce의 크기·스택·함수 중첩 한도를 적용한다.
 */
export function formulaText(
  tokens: Buffer, sharedCell?: Position, sheetNames?: FormulaSheets,
  context?: {
    ifError?: boolean; blankNames?: ReadonlySet<number>; definedName?: DefinedName; nameIndices?: number[]
    macroLabel?: (name: string) => boolean
    legacy?: boolean; onBlock?: (name: "IF" | "END.IF") => void
    linkUsage?: { used: boolean }
  },
  extra?: Buffer,
): string | undefined {
  const macroLabel = context?.macroLabel
  let size = tokens.length
  if (size > 1800) return
  const stack: Expression[] = []
  let literalNameError = false
  let hasLegacy = false
  let usedLinks = false
  let spaces = 0
  let space = ""
  let extraAt = 0
  let memory: MemoryFrame | undefined
  const literal = (text: string, ref = false, source?: Expression["source"], precedence = 11) =>
    stack.push({ ref, source, text: text && space + text, precedence, depth: 0 })
  let at = 0
  while (at < tokens.length) {
    const ptg = tokens[at++]
    if (ptg >= 0x80) return
    const kind = ptg >= 0x40 ? (ptg & 0x1f) | 0x20 : ptg
    // 매크로 시트는 상수와 이름, 허용한 함수만 읽는다. 외부 참조·간접 호출은 받지 않는다.
    if (macroLabel && kind !== 0x16 && kind !== 0x17 && (kind < 0x1d || kind > 0x23 || kind === 0x20)) return
    const frame: MemoryFrame | undefined = memory
    if (frame && !frame.functions && ((kind >= 0x21 && kind <= 0x23) || (kind >= 0x26 && kind <= 0x29) || kind >= 0x39)) return
    if (kind >= 0x03 && kind <= 0x11) {
      const right = stack.pop(), left = stack.pop()
      if (!left?.text || !right?.text || left.branch || right.branch || left.callable || right.callable) return
      const ref = kind >= 0x0f
      if (ref && (!left.ref || !right.ref)) return
      const [op, precedence] = BINARY[kind - 3]
      const a = left.precedence < precedence ? "(" + left.text + ")" : left.text
      const b = right.precedence <= precedence ? "(" + right.text + ")" : right.text
      stack.push({ ref, text: a + space + op + b, precedence, depth: Math.max(left.depth, right.depth) })
    } else if (kind >= 0x12 && kind <= 0x15) {
      const arg = stack.pop()
      if (!arg?.text || arg.branch || arg.callable) return
      const precedence = kind === 0x15 ? 11 : kind === 0x14 ? 6 : 7
      const inner = kind === 0x15 || arg.precedence < precedence ? "(" + arg.text + ")" : arg.text
      const sign = kind === 0x12 ? "+" : kind === 0x13 ? "-" : ""
      const text = kind === 0x14 ? inner + space + "%" : space + sign + inner
      stack.push({ text, precedence, depth: arg.depth, ref: kind === 0x15 && arg.ref })
    } else if (kind === 0x16) {
      literal("") // PtgMissArg
    } else if (kind === 0x17) {
      if (at + 2 > tokens.length) return
      const count = tokens[at++], wide = tokens[at++]
      const end = at + count * (wide ? 2 : 1)
      if (wide > 1 || end > tokens.length) return
      const s = tokens.toString(wide ? "utf16le" : "latin1", at, end)
      if (/[\0\ud800-\udfff]/u.test(s)) return
      if (macroLabel && !/^[\p{L}\p{M}\p{Nd}_. ]+$/u.test(s) && !/^[RC0-9:\[\]+-]+$/i.test(s)) return
      literal('"' + s.replaceAll('"', '""') + '"', false, "string")
      if (!wide) size += count
      at = end
    } else if (kind === 0x19) {
      if (at + 3 > tokens.length) return
      const attr = tokens[at++], data = tokens.readUInt16LE(at)
      at += 2
      if (attr === 0x10) {
        const sum = call(stack, "SUM", 1, at)
        if (!sum) return
        sum.text = space + sum.text
        stack.push(sum)
      } else if (attr === 0x04) {
        const arg = stack.at(-1)
        const bytes = (data + 1) * 2
        if (!arg || arg.branch || !data || data > 29 || at + bytes > tokens.length || tokens.readUInt16LE(at) !== bytes) return
        const ends = []
        for (let i = 1; i <= data; i++) ends.push(at + tokens.readUInt16LE(at + i * 2))
        arg.branch = { kind: "choose", ends }
        at += bytes
      } else if (attr === 0x02 || attr === 0x08 || (attr === 0 && hasLegacy)) {
        const arg = stack.at(-1)
        if (!arg || arg.branch) return
        const target = at + data + (attr === 0x02 ? 0 : 1)
        // 구형 NXL은 식 끝의 세 인자 IF에서 두 PtgAttrGoto의 플래그만 0으로 저장하기도 한다.
        if (attr === 0 && (!arg.text || target !== tokens.length)) return
        if (target > tokens.length) return
        arg.branch = { kind: attr === 0x02 ? "if" : attr === 0 ? "nxlGoto" : "goto", after: at, target }
      } else if (attr === 0x40 || attr === 0x41) {
        if ((data & 0xff) > 6 || at === tokens.length || (attr === 0x41 && at !== 4)) return
        if (context?.legacy && attr === 0x40 && (data & 0xff) === 0 && data > 0) {
          const count = data >>> 8
          spaces += count
          if (spaces > 1800) return
          space += " ".repeat(count)
          continue
        }
      } else if (attr !== 0x01 || at !== 4) return
    } else if (kind === 0x1c || kind === 0x1d) {
      if (at >= tokens.length) return
      const n = tokens[at++]
      const text = kind === 0x1c ? ERRORS[n] : ["FALSE", "TRUE"][n]
      if (!text) return
      if (text === "#NAME?") literalNameError = true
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
    } else if (kind === 0x20) {
      if (!extra || at + 7 > tokens.length) return
      const array = arrayLiteral(extra, extraAt, ERRORS)
      if (!array) return
      literal(array.text)
      extraAt = array.end
      at += 7
      size += 7
    } else if (kind === 0x21 || kind === 0x22) {
      const variable = kind === 0x22
      if (at + (variable ? 3 : 2) > tokens.length) return
      const count = variable ? tokens[at++] : undefined
      const id = tokens.readUInt16LE(at)
      at += 2
      if (context?.onBlock && ((id === 1 && count === 1) || (id === 225 && !variable))) {
        const name = id === 1 ? "IF" : "END.IF"
        const argc = count ?? 0
        if (at !== tokens.length || stack.length !== argc || stack[0]?.branch) return
        const result = call(stack, name, argc, at)
        if (!result) return
        context.onBlock(name)
        result.text = space + result.text
        stack.push(result)
        continue
      }
      const command = (id & 0x8000) !== 0
      if (command && (!variable || at !== tokens.length)) return
      if (macroLabel && id === 0x8011) {
        // RUN은 통합 문서의 이름과 정확히 일치하는 단일 문자열만 표시한다.
        if (stack.length !== 1 || stack[0].source !== "string" || !macroLabel(stack[0].text.slice(1, -1))) return
      }
      // 일부 NXL은 BIFF8에 없는 [MS-XLSB] Ftab 번호를 쓴다.
      const fn = macroLabel ? MACRO_TEXT[id]
        : id === 255 ? [undefined, 1, 30] as const
        : id === 0x01e0 && context?.ifError ? ["IFERROR", 2] as const
        : FUNCTIONS[id] ?? (context?.legacy && (command ? COMMANDS[id & 0x7fff] : LEGACY_FUNCTIONS[id]))
      if (!fn) return
      const [name, min, max] = fn
      // 구형 파일은 GETPIVOTDATA(PtgArea, PtgStr)를 PtgFunc로도 저장한다.
      if (count === undefined) {
        if (max !== undefined && !(id === 358 && stack.at(-2)?.source === "area" && stack.at(-1)?.source === "string")) return
      } else if (max === undefined || count < min || count > max) return
      // GETPIVOTDATA는 세 번째까지 단독 인자가 가능하고 이후에는 필드와 항목이 쌍을 이룬다.
      if (id === 358 && count !== undefined && count > 3 && count % 2 !== 0) return
      const result = call(stack, name, count ?? min, at)
      if (!result) return
      result.ref = ptg < 0x40
      if (LEGACY_FUNCTIONS[id]) hasLegacy = true
      result.text = space + result.text
      stack.push(result)
    } else if (kind === 0x23) { // PtgName
      if (at + 4 > tokens.length || !context) return
      const index = tokens.readUInt32LE(at)
      if (context.blankNames?.has(index) && context.nameIndices) {
        context.nameIndices.push(index)
        literal("#NAME?")
      } else {
        const entry = context.definedName?.(index)
        if (!entry || (entry.callable && (macroLabel || ptg !== 0x23))) return
        const text = entry.callable === "IFERROR" ? "IFERROR" : entry.name
        const unbound = entry.unbound && ptg === 0x23
        stack.push({ text: space + text, precedence: 11, depth: 0, ref: !entry.callable, callable: entry.callable, unbound })
      }
      at += 4
    } else if (kind >= 0x26 && kind <= 0x29) {
      if (kind === 0x27 && !ERRORS[tokens[at]]) return
      const functions = kind === 0x29
      if (!functions) at += 4
      if (at + 2 > tokens.length) return
      const end = at + 2 + tokens.readUInt16LE(at)
      at += 2
      if (end <= at || end > (frame?.end ?? tokens.length)) return
      if (kind === 0x26) {
        if (!extra) return
        const next = memoryEnd(extra, extraAt)
        if (next === undefined) return
        extraAt = next
      }
      memory = { end, base: stack.length, prior: stack.at(-1), functions, parent: frame }
    } else if (kind === 0x2a || kind === 0x2b || kind === 0x3c || kind === 0x3d) {
      const area = kind === 0x2b || kind === 0x3d
      let prefix = ""
      if (kind >= 0x3c) {
        if (at + 2 > tokens.length) return
        const sheet = sheetNames?.get(tokens.readUInt16LE(at))
        if (!sheet) return
        usedLinks = true
        prefix = sheet
        at += 2
      }
      at += area ? 8 : 4
      if (at > tokens.length) return
      size += area ? (kind === 0x3d ? 5 : 4) : 2
      literal(prefix + "#REF!")
    } else if (kind === 0x39) { // PtgNameX
      if (at + 6 > tokens.length) return
      const ixti = tokens.readUInt16LE(at), index = tokens.readUInt32LE(at + 2)
      if (sheetNames?.selfNames?.has(ixti)) {
        // 일부 구형 문서는 자기 문서의 전역 XTI와 Lbl 서수를 PtgNameX에 담는다.
        const entry = context?.definedName?.(index)
        if (!entry || entry.callable) return
        literal(entry.name, true)
      } else {
        const name = sheetNames?.linkedNames?.get(ixti)?.[index - 1]
        if (!name) return
        if (name.kind === "item") literal(name.text, true)
        else stack.push({ text: space + name.text, precedence: 11, depth: 0, callable: true })
      }
      usedLinks = true
      at += 6
    } else if (kind === 0x24 || kind === 0x25 || kind === 0x2c || kind === 0x2d || kind === 0x3a || kind === 0x3b) {
      let prefix = ""
      if (kind === 0x3a || kind === 0x3b) { // PtgRef3d·PtgArea3d
        if (at + 2 > tokens.length) return
        const sheet = sheetNames?.get(tokens.readUInt16LE(at))
        if (!sheet) return
        usedLinks = true
        prefix = sheet
        at += 2
      }
      const relative = kind === 0x2c || kind === 0x2d
      if (relative && !sharedCell) return
      const origin = relative ? sharedCell : undefined
      const area = kind === 0x25 || kind === 0x2d || kind === 0x3b
      if (at + (area ? 8 : 4) > tokens.length) return
      const firstRow = tokens.readUInt16LE(at), firstCol = tokens.readUInt16LE(at + (area ? 4 : 2))
      const first = address(firstRow, firstCol, origin)
      if (!first) return
      if (area) {
        const lastRow = tokens.readUInt16LE(at + 2), lastCol = tokens.readUInt16LE(at + 6)
        const last = address(lastRow, lastCol, origin)
        if (!last || last.row < first.row || last.col < first.col) return
        // 한 토큰인 영역도 표시할 때는 PtgRange와 같은 ':' 연산이다.
        literal(prefix + first.text + ":" + last.text, true, kind === 0x25 ? "area" : undefined, RANGE)
      } else literal(prefix + first.text, true)
      at += area ? 8 : 4
      size += area ? 4 : 2
    } else return
    if (frame) {
      if (at > frame.end || (frame.base && stack[frame.base - 1] !== frame.prior)) return
      if (at === frame.end) {
        if (kind < 0x0f || kind > 0x11 || stack.length !== frame.base + 1) return
        memory = frame.parent
      }
    }
    space = ""
    if (size > 1800 || stack.length > 40) return
  }
  const ambiguousNameError = literalNameError && context?.nameIndices?.length
  if (ambiguousNameError || memory || extraAt !== (extra?.length ?? 0)) return
  if (stack.length === 1 && stack[0].text && !stack[0].branch && !stack[0].callable) {
    if (context?.linkUsage) context.linkUsage.used = usedLinks
    return stack[0].text
  }
}
