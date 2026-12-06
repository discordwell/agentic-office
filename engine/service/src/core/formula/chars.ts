// The characters of names in a formula. In ASCII, a name holds letters, digits, "_", "." and "\", and "?" after
// the first character. Past ASCII every character but a space or a control is a name's: Excel writes the sheet
// Sheet・1 unquoted (unicodeSheetName.xlsx in POI), and none of its operators lies there.
const WIDE_PART = /[^\p{Z}\p{C}]/u;
const NAME_START = /[\p{L}_\\]/u;

function ascii(c: number): "letter" | "digit" | "other" | "wide" {
  if (c >= 0x80) return "wide";
  if ((c >= 0x41 && c <= 0x5a) || (c >= 0x61 && c <= 0x7a)) return "letter";
  return c >= 0x30 && c <= 0x39 ? "digit" : "other";
}

function wide(test: RegExp, text: string, at: number): boolean {
  const cp = text.codePointAt(at);
  return cp !== undefined && test.test(String.fromCodePoint(cp));
}

/** NaN reads as no character. */
export function isIdentStart(c: number): boolean {
  const kind = ascii(c);
  if (kind === "letter") return true;
  if (kind === "wide") return NAME_START.test(String.fromCharCode(c));
  return c === 0x5f || c === 0x5c;
}

export function isIdentPart(c: number): boolean {
  const kind = ascii(c);
  if (kind === "letter" || kind === "digit") return true;
  if (kind === "wide") return WIDE_PART.test(String.fromCharCode(c));
  return c === 0x5f || c === 0x2e || c === 0x5c || c === 0x3f;
}

function scanWith(text: string, at: number, ok: (c: number) => boolean, test: RegExp): number {
  let i = at;
  while (i < text.length) {
    const c = text.charCodeAt(i);
    if (c < 0x80 ? !ok(c) : !wide(test, text, i)) break;
    i += c >= 0xd800 && c <= 0xdbff ? 2 : 1;
  }
  return i;
}

/** The end of the run of name characters that starts at `at`. */
export function scanIdent(text: string, at: number): number {
  return scanWith(text, at, isIdentPart, WIDE_PART);
}

/** The end of an unquoted sheet name: in ASCII, letters, digits, "_" and ".". */
export function scanSheetName(text: string, at: number): number {
  return scanWith(
    text,
    at,
    (c) => ascii(c) === "letter" || ascii(c) === "digit" || c === 0x5f || c === 0x2e,
    WIDE_PART,
  );
}
