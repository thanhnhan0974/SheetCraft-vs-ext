/**
 * Excel number-format codes rendered to text, for display only.
 *
 * Covers what workbooks commonly carry and what the toolbar applies: fixed
 * decimals, thousands separators, percent, scientific, currency literals,
 * negative/zero sections, and date/time codes. Anything else (fractions,
 * conditions) falls back to the plain display, so an unknown code never hides
 * a value.
 */

const MONTHS = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December",
]
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]

/** Excel's day 0 is 1899-12-30 (it counts the 1900 leap-year bug). */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30)
const DAY_MS = 86400000

/** Codes that mean "no particular format". `mm-dd-yy` is Excel's built-in 14,
 * which Excel shows in the reader's locale, so it keeps our ISO date display. */
export function isGeneralFormat(code: string | undefined): boolean {
  if (!code) return true
  const lower = code.trim().toLowerCase()
  return lower === "" || lower === "general" || lower === "@" || lower === "mm-dd-yy"
}

/** Split on `;` outside quotes and brackets. */
function sections(code: string): string[] {
  const out: string[] = []
  let current = ""
  let quoted = false
  let bracket = false
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]
    if (ch === "\\" && !quoted) {
      current += ch + (code[i + 1] ?? "")
      i++
      continue
    }
    if (ch === '"') quoted = !quoted
    else if (!quoted && ch === "[") bracket = true
    else if (!quoted && ch === "]") bracket = false
    if (ch === ";" && !quoted && !bracket) {
      out.push(current)
      current = ""
    } else current += ch
  }
  out.push(current)
  return out
}

/** Tokens: literals (already unquoted) and format characters. */
type Token = { literal: string } | { code: string }

function tokenize(section: string): Token[] {
  const tokens: Token[] = []
  for (let i = 0; i < section.length; i++) {
    const ch = section[i]
    if (ch === '"') {
      const end = section.indexOf('"', i + 1)
      const stop = end < 0 ? section.length : end
      tokens.push({ literal: section.slice(i + 1, stop) })
      i = stop
    } else if (/^(am\/pm|a\/p)/i.test(section.slice(i))) {
      const marker = /^(am\/pm|a\/p)/i.exec(section.slice(i))![1].toLowerCase()
      tokens.push({ code: marker })
      i += marker.length - 1
    } else if (/[eE]/.test(ch) && /[+-]/.test(section[i + 1] ?? "")) {
      tokens.push({ code: "E" + section[i + 1] })
      i++
    } else if (ch === "\\") {
      tokens.push({ literal: section[i + 1] ?? "" })
      i++
    } else if (ch === "_") {
      tokens.push({ literal: " " })
      i++
    } else if (ch === "*") {
      i++
    } else if (ch === "[") {
      const end = section.indexOf("]", i)
      const inner = section.slice(i + 1, end < 0 ? section.length : end)
      // [$€-407] is a currency symbol; [Red], [$-409] and [>100] are dropped.
      const currency = /^\$([^-\]]*)/.exec(inner)
      if (currency && currency[1]) tokens.push({ literal: currency[1] })
      else if (/^h+$|^m+$|^s+$/i.test(inner)) tokens.push({ code: inner })
      i = end < 0 ? section.length : end
    } else if (/[$\-+/():!^&'~{}<>=, ]/.test(ch) && !/[0#?.,]/.test(ch)) {
      tokens.push({ literal: ch })
    } else {
      tokens.push({ code: ch })
    }
  }
  return tokens
}

function codeText(tokens: Token[]): string {
  return tokens.map((t) => ("code" in t ? t.code : "")).join("")
}

const DATE_CODE = /[ymdhs]/i

/**
 * Format a number or date with an Excel code, or undefined when the code is
 * general or unsupported, so the caller shows the plain value instead.
 */
export function formatNumber(value: number | Date, code: string | undefined): string | undefined {
  if (isGeneralFormat(code)) return undefined
  const parts = sections(code as string)
  const serial = value instanceof Date ? (value.getTime() - EXCEL_EPOCH) / DAY_MS : value
  if (!Number.isFinite(serial)) return undefined

  let section = parts[0]
  let number = serial
  let explicitSign = false
  if (serial < 0 && parts.length >= 2 && parts[1] !== "") {
    section = parts[1]
    number = -serial
    explicitSign = true
  } else if (serial === 0 && parts.length >= 3 && parts[2] !== "") {
    section = parts[2]
  }

  const tokens = tokenize(section)
  const codes = codeText(tokens)
  if (/[?]\/|\/[?#0]/.test(codes)) return undefined
  if (DATE_CODE.test(codes.replace(/E[+-]/gi, ""))) {
    return formatDate(serial, tokens)
  }
  return formatPlainNumber(number, tokens, explicitSign)
}

function formatPlainNumber(value: number, tokens: Token[], explicitSign: boolean): string | undefined {
  const codes = codeText(tokens)
  const first = codes.search(/[0#?]/)
  if (first < 0) {
    // A section with no digits ("-" for zero, or pure text): its literals.
    return tokens.map((t) => ("literal" in t ? t.literal : t.code === "@" ? "" : t.code)).join("")
  }
  // Fractions ("# ?/?") are not supported: the caller shows the raw number.
  if (tokens.some((t) => ("literal" in t ? t.literal : t.code) === "/")) return undefined

  let n = value
  const percent = (codes.match(/%/g) ?? []).length
  n *= Math.pow(100, percent)

  const sci = /E([+-])/i.exec(codes)
  const mantissaCodes = sci ? codes.slice(0, sci.index) : codes
  // Trailing commas after the last digit scale by 1000 each.
  const scale = /([0#?])(,+)(?![0#?])/.exec(mantissaCodes)
  if (scale) n /= Math.pow(1000, scale[2].length)

  const dot = mantissaCodes.indexOf(".")
  const decimals = dot < 0 ? "" : (mantissaCodes.slice(dot + 1).match(/[0#?]/g) ?? []).join("")
  const integerCodes = dot < 0 ? mantissaCodes : mantissaCodes.slice(0, dot)
  const minInt = (integerCodes.match(/0/g) ?? []).length
  const grouping = /[0#?],[0#?]/.test(integerCodes)

  let exponent = 0
  if (sci && n !== 0) {
    exponent = Math.floor(Math.log10(Math.abs(n)))
    n /= Math.pow(10, exponent)
  }

  const negative = n < 0 && !explicitSign
  let [intPart, fracPart = ""] = Math.abs(n).toFixed(decimals.length).split(".")
  if (sci && intPart.length > 1) {
    // Rounding carried the mantissa to 10.
    exponent += 1
    ;[intPart, fracPart = ""] = (Math.abs(n) / 10).toFixed(decimals.length).split(".")
  }
  // Optional decimal places (#) drop their trailing zeros.
  const required = (decimals.match(/0/g) ?? []).length
  while (fracPart.length > required && fracPart.endsWith("0")) fracPart = fracPart.slice(0, -1)
  if (intPart === "0" && minInt === 0) intPart = ""
  intPart = intPart.padStart(minInt, "0")
  if (grouping) intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",")

  let digits = intPart + (decimals.length > 0 && (fracPart !== "" || dot >= 0) ? "." + fracPart : "")
  if (digits.endsWith(".") && required === 0) digits = digits.slice(0, -1)
  if (sci) {
    const expDigits = (codes.slice(sci.index + 2).match(/0/g) ?? []).length || 1
    const sign = exponent < 0 ? "-" : sci[1] === "+" ? "+" : ""
    digits += "E" + sign + String(Math.abs(exponent)).padStart(expDigits, "0")
  }

  // Literals before the first digit placeholder and after the last one.
  let prefix = ""
  let suffix = ""
  let seenDigit = false
  for (const token of tokens) {
    if ("literal" in token) {
      if (seenDigit) suffix += token.literal
      else prefix += token.literal
      continue
    }
    if (/[0#?.,]/.test(token.code) || (sci && /[Ee+-]/.test(token.code))) {
      seenDigit = true
      continue
    }
    if (token.code === "%") {
      if (seenDigit) suffix += "%"
      else prefix += "%"
    }
  }
  return (negative ? "-" : "") + prefix + digits + suffix
}

function formatDate(serial: number, tokens: Token[]): string | undefined {
  if (serial < 0) return undefined
  const date = new Date(EXCEL_EPOCH + Math.round(serial * DAY_MS / 1000) * 1000)
  const codes = codeText(tokens).toLowerCase()
  const twelveHour = /am\/pm|a\/p/.test(codes)

  // Merge runs of the same letter so "yyyy" is one token.
  const runs: Token[] = []
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]
    if ("literal" in token) {
      runs.push(token)
      continue
    }
    const letter = token.code.toLowerCase()
    const last = runs[runs.length - 1]
    if (last && "code" in last && /^[ymdhs]+$/.test(last.code) && last.code[0] === letter && /[ymdhs]/.test(letter)) {
      last.code += letter
    } else {
      runs.push({ code: /[ymdhs]/.test(letter) ? letter : token.code })
    }
  }

  const hours = date.getUTCHours()
  let out = ""
  runs.forEach((run, index) => {
    if ("literal" in run) {
      out += run.literal
      return
    }
    const code = run.code
    switch (code[0]) {
      case "y":
        out += code.length <= 2 ? String(date.getUTCFullYear()).slice(-2) : String(date.getUTCFullYear())
        return
      case "m": {
        // "m" after an hour or before seconds means minutes.
        const prev = runs.slice(0, index).reverse().find((r) => "code" in r && /^[ymdhs]/.test(r.code))
        const next = runs.slice(index + 1).find((r) => "code" in r && /^[ymdhs]/.test(r.code))
        const minutes =
          code.length <= 2 &&
          ((prev && "code" in prev && prev.code[0] === "h") || (next && "code" in next && next.code[0] === "s"))
        if (minutes) {
          out += code.length === 2 ? pad(date.getUTCMinutes()) : String(date.getUTCMinutes())
          return
        }
        const month = date.getUTCMonth()
        if (code.length === 1) out += String(month + 1)
        else if (code.length === 2) out += pad(month + 1)
        else if (code.length === 3) out += MONTHS[month].slice(0, 3)
        else if (code.length === 5) out += MONTHS[month][0]
        else out += MONTHS[month]
        return
      }
      case "d": {
        const day = date.getUTCDate()
        if (code.length === 1) out += String(day)
        else if (code.length === 2) out += pad(day)
        else if (code.length === 3) out += DAYS[date.getUTCDay()].slice(0, 3)
        else out += DAYS[date.getUTCDay()]
        return
      }
      case "h": {
        const h = twelveHour ? ((hours + 11) % 12) + 1 : hours
        out += code.length >= 2 ? pad(h) : String(h)
        return
      }
      case "s":
        out += code.length >= 2 ? pad(date.getUTCSeconds()) : String(date.getUTCSeconds())
        return
      case "a":
        out += code === "a/p" ? (hours < 12 ? "a" : "p") : hours < 12 ? "AM" : "PM"
        return
      default:
        if (code !== "@") out += code
    }
  })
  return out
}

function pad(n: number): string {
  return n < 10 ? "0" + n : String(n)
}

/**
 * The format the "more/fewer decimal places" buttons produce. With no format
 * yet, it starts from the decimals the value already shows, as Sheets does.
 */
export function adjustDecimals(code: string | undefined, delta: 1 | -1, value: unknown): string {
  if (isGeneralFormat(code)) {
    const shown = typeof value === "number" ? (String(value).split(".")[1] ?? "").length : 0
    const places = Math.max(0, shown + delta)
    return places > 0 ? "0." + "0".repeat(places) : "0"
  }
  return sections(code as string)
    .map((section) => {
      const match = /([0#?][0#?,]*)(\.[0#?]*)?/.exec(section)
      if (!match) return section
      const fraction = match[2] ?? ""
      const places = Math.max(0, Math.max(0, fraction.length - 1) + delta)
      const replaced = match[1] + (places > 0 ? "." + "0".repeat(places) : "")
      return section.slice(0, match.index) + replaced + section.slice(match.index + match[0].length)
    })
    .join(";")
}
