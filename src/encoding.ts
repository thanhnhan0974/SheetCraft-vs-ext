/**
 * Text encodings for CSV and TSV files, without a dependency: decoding uses
 * the WHATWG TextDecoder built into Node, and encoding inverts it.
 */

/** Encodings offered by "Reopen with Encoding", by their WHATWG names. */
export const ENCODINGS: { id: string; label: string }[] = [
  { id: "utf-8", label: "UTF-8" },
  { id: "utf-16le", label: "UTF-16 LE" },
  { id: "utf-16be", label: "UTF-16 BE" },
  { id: "shift_jis", label: "Japanese (Shift JIS)" },
  { id: "euc-jp", label: "Japanese (EUC-JP)" },
  { id: "windows-1258", label: "Vietnamese (Windows 1258)" },
  { id: "gbk", label: "Simplified Chinese (GBK)" },
  { id: "gb18030", label: "Simplified Chinese (GB 18030)" },
  { id: "big5", label: "Traditional Chinese (Big5)" },
  { id: "euc-kr", label: "Korean (EUC-KR)" },
  { id: "windows-874", label: "Thai (Windows 874)" },
  { id: "windows-1252", label: "Western (Windows 1252)" },
  { id: "iso-8859-15", label: "Western (ISO 8859-15)" },
  { id: "macintosh", label: "Western (Mac Roman)" },
  { id: "windows-1250", label: "Central European (Windows 1250)" },
  { id: "iso-8859-2", label: "Central European (ISO 8859-2)" },
  { id: "windows-1251", label: "Cyrillic (Windows 1251)" },
  { id: "koi8-r", label: "Cyrillic (KOI8-R)" },
  { id: "koi8-u", label: "Cyrillic (KOI8-U)" },
  { id: "ibm866", label: "Cyrillic (CP 866)" },
  { id: "windows-1253", label: "Greek (Windows 1253)" },
  { id: "windows-1254", label: "Turkish (Windows 1254)" },
  { id: "windows-1255", label: "Hebrew (Windows 1255)" },
  { id: "windows-1256", label: "Arabic (Windows 1256)" },
  { id: "windows-1257", label: "Baltic (Windows 1257)" },
]

export function encodingLabel(id: string): string {
  return ENCODINGS.find((e) => e.id === id)?.label ?? id
}

/** The WHATWG name for a VS Code `files.encoding` value such as "shiftjis". */
export function fromVscodeEncoding(id: string | undefined): string | undefined {
  if (!id) return undefined
  const known: Record<string, string> = {
    utf8: "utf-8", utf8bom: "utf-8", utf16le: "utf-16le", utf16be: "utf-16be",
    shiftjis: "shift_jis", eucjp: "euc-jp", euckr: "euc-kr", gb2312: "gbk",
    cp950: "big5", big5hkscs: "big5", cp866: "ibm866", macroman: "macintosh",
    koi8r: "koi8-r", koi8u: "koi8-u",
  }
  const label = known[id] ?? id.replace(/^(windows|iso8859)-?(\d+)$/, (_, kind, n) =>
    kind === "windows" ? `windows-${n}` : `iso-8859-${n}`,
  )
  try {
    return new TextDecoder(label).encoding
  } catch {
    return undefined
  }
}

function isValid(raw: Uint8Array, encoding: string): boolean {
  try {
    new TextDecoder(encoding, { fatal: true }).decode(raw)
    return true
  } catch {
    return false
  }
}

// Full-width kana: Latin text misread as Shift JIS or EUC-JP yields kanji or
// half-width katakana, almost never these.
const KANA = /[\u3041-\u30ff]/

export interface Decoded {
  /** The text, with a leading U+FEFF kept so the CSV dialect can see the BOM. */
  text: string
  encoding: string
  /** True when the file isn't UTF-8 and nobody chose the encoding. */
  guessed: boolean
  /** True when some bytes aren't valid in the encoding and show as U+FFFD. */
  lossy: boolean
}

/**
 * Decode a text file. A chosen encoding wins; otherwise a BOM, then UTF-8 if
 * the bytes are valid UTF-8, then `fallback` (VS Code's files.encoding),
 * Japanese if it reads as kana, and finally Windows 1252, which maps every
 * byte and so never loses one.
 */
export function decodeBytes(raw: Uint8Array, chosen?: string, fallback?: string): Decoded {
  const bom =
    raw[0] === 0xef && raw[1] === 0xbb && raw[2] === 0xbf ? "utf-8"
      : raw[0] === 0xff && raw[1] === 0xfe ? "utf-16le"
        : raw[0] === 0xfe && raw[1] === 0xff ? "utf-16be"
          : undefined
  let encoding = chosen ?? bom
  let guessed = false
  if (!encoding) {
    if (isValid(raw, "utf-8")) {
      encoding = "utf-8"
    } else {
      guessed = true
      encoding =
        (fallback && fallback !== "utf-8" && isValid(raw, fallback) ? fallback : undefined) ??
        ["shift_jis", "euc-jp"].find(
          (candidate) => isValid(raw, candidate) && KANA.test(new TextDecoder(candidate).decode(raw)),
        ) ??
        "windows-1252"
    }
  }
  const text = new TextDecoder(encoding, { ignoreBOM: true }).decode(raw)
  return {
    // Windows 1258 keeps tone marks apart; compose them as typed text is, so
    // find and filters match. encodeText splits them again.
    text: encoding === "windows-1258" ? text.normalize("NFC") : text,
    encoding,
    guessed,
    lossy: !isValid(raw, encoding),
  }
}

const tables = new Map<string, Map<string, number[]>>()
const MARK = /\p{M}/u

// Big5 lists these twice; the WHATWG encoder (and Windows) write the later code,
// and some readers take the earlier one for other characters (A2CC as 〸).
const BIG5_LAST = new Set("═╞╡╪十卅")

/**
 * Character → bytes for a legacy encoding, found by decoding every sequence
 * (one and two bytes, plus EUC-JP's three-byte JIS X 0212 and GB 18030's
 * four-byte BMP range). The first sequence found for a character wins, as in
 * the WHATWG encoders. GB 18030 beyond the BMP is computed in `encodeText`.
 */
function encoderTable(encoding: string): Map<string, number[]> {
  let table = tables.get(encoding)
  if (table) return table
  const found = new Map<string, number[]>()
  const decoder = new TextDecoder(encoding)
  const add = (bytes: number[]) => {
    const text = decoder.decode(Uint8Array.from(bytes))
    // A bad or incomplete sequence decodes to U+FFFD, or to more than one character.
    if (text === "\ufffd" || [...text].length !== 1) return false
    if (!found.has(text) || (encoding === "big5" && BIG5_LAST.has(text))) found.set(text, bytes)
    return true
  }
  const leads: number[] = []
  for (let byte = 0; byte < 256; byte++) if (!add([byte])) leads.push(byte)
  // Shift JIS repeats IBM's extensions under leads 0xED-0xEE; like the WHATWG
  // encoder (and Windows), prefer the 0xFA-0xFC copies.
  if (encoding === "shift_jis") {
    leads.sort((a, b) => Number(a === 0xed || a === 0xee) - Number(b === 0xed || b === 0xee))
  }
  for (const lead of leads) for (let trail = 0; trail < 256; trail++) add([lead, trail])
  if (encoding === "euc-jp") {
    for (let b = 0xa1; b < 0xff; b++) for (let c = 0xa1; c < 0xff; c++) add([0x8f, b, c])
  }
  if (encoding === "gb18030") {
    for (let a = 0x81; a < 0x85; a++) for (let b = 0x30; b < 0x3a; b++) {
      for (let c = 0x81; c < 0xff; c++) for (let d = 0x30; d < 0x3a; d++) add([a, b, c, d])
    }
  }
  table = found
  tables.set(encoding, table)
  return table
}

/** Encode text, refusing characters the encoding can't hold rather than dropping them. */
export function encodeText(text: string, encoding: string): Uint8Array {
  if (encoding === "utf-8") return Buffer.from(text, "utf8")
  if (encoding === "utf-16le") return Buffer.from(text, "utf16le")
  if (encoding === "utf-16be") return Buffer.from(text, "utf16le").swap16()

  const table = encoderTable(encoding)
  const bytesOf = (char: string): number[] | undefined => {
    const point = char.codePointAt(0)!
    if (encoding !== "gb18030" || point <= 0xffff) return table.get(char)
    // GB 18030 maps the supplementary planes linearly from 90 30 81 30.
    const n = point - 0x10000
    return [0x90 + Math.floor(n / 12600), 0x30 + Math.floor(n / 1260) % 10, 0x81 + Math.floor(n / 10) % 126, 0x30 + n % 10]
  }
  const encodable = (chars: string[]) => chars.every((char) => bytesOf(char))
  const split = (cluster: string): string[] => {
    const chars = [...cluster]
    if (encodable(chars)) return chars
    // Typed text is precomposed, but encodings such as Windows 1258 store a
    // letter and its tone mark apart ("ậ" is "â" plus a dot below): compose
    // the letter with one mark and keep the others loose.
    const [base, ...marks] = [...cluster.normalize("NFD")]
    const option = [
      ...marks.map((mark, i) => [(base + mark).normalize("NFC"), ...marks.filter((_, j) => j !== i)]),
      [base, ...marks],
    ].find(encodable)
    if (option) return option
    const char = chars.find((part) => !bytesOf(part))!
    const code = char.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0")
    throw new Error(
      `"${char}" (U+${code}) can't be saved as ${encodingLabel(encoding)}. ` +
      "Remove it, or convert the file to UTF-8 first (Reopen Editor With… → Text Editor, then Save with Encoding).",
    )
  }
  // The same few clusters need splitting over and over (one per toned letter).
  const splits = new Map<string, string[]>()

  let out = new Uint8Array(text.length * 2 + 4)
  let length = 0
  const write = (bytes: number[]) => {
    // A character is at most four bytes; grow rather than drop the rest.
    if (length + 4 > out.length) {
      const bigger = new Uint8Array(out.length * 2)
      bigger.set(out)
      out = bigger
    }
    for (const byte of bytes) out[length++] = byte
  }
  // Every combining mark is at or above U+0300, so most text skips the regex.
  const isMarkAt = (at: number) => text.charCodeAt(at) >= 0x300 && MARK.test(text[at])

  let at = 0
  while (at < text.length) {
    // A letter with the marks after it: normalising can move a mark across
    // characters (Ä + dot below is Ạ + diaeresis), so split letters by cluster.
    const start = at
    at += text.codePointAt(at)! > 0xffff ? 2 : 1
    const alone = at
    while (at < text.length && isMarkAt(at)) at++
    const cluster = text.slice(start, at)
    const direct = at === alone ? bytesOf(cluster) : undefined
    if (direct) {
      write(direct)
      continue
    }
    let chars = splits.get(cluster)
    if (!chars) splits.set(cluster, (chars = split(cluster)))
    for (const char of chars) write(bytesOf(char)!)
  }
  return out.slice(0, length)
}
