// The formula tokenizer. It reads a formula as the file holds it, with no leading "=", prefixes included. Every
// character belongs to one token, and a reference keeps what it was written with, so printTokens gives the text
// back byte for byte. A formula it cannot read gets no tokens: parsed: false.
import { emptiedToo } from "@agentic-office/contracts/marks";
import { scanNumber, scanPrefix, scanString, scanStructured, scanTarget } from "./lex.ts";
import { isIdentPart, isIdentStart, scanIdent } from "./chars.ts";
import type { Prefix, Target, Token, TokenKind, Tokenized } from "./syntax.ts";

const SPACE = /[ \t\r\n]+/y;
const OPERATOR = /<>|<=|>=|[-+*/^&=<>%:@]/y;
// Excel's error literals, longest first so #N/A does not stop #NAME?.
const ERRORS =
  /#(?:GETTING_DATA|DIV\/0!|NULL!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|EXTERNAL!|PYTHON!)/iy;
const BOOL = /(?:TRUE|FALSE)/iy;

function sticky(re: RegExp, text: string, at: number): number {
  re.lastIndex = at;
  return re.test(text) ? re.lastIndex : -1;
}

type Step = { readonly token: Token; readonly next: number } | { readonly fault: string };

/** After an operand, "#" is the spill operator of the shown form, A1#. */
function endsOperand(prev: Token | undefined): boolean {
  return prev !== undefined && (prev.kind === "ref" || prev.kind === "close");
}

function punctuation(text: string, i: number, prev: Token | undefined): Step | null {
  const c = text[i];
  const one = (kind: Exclude<TokenKind, "ref" | "func">): Step => ({
    token: { kind, start: i, end: i + 1 },
    next: i + 1,
  });
  if (c === "(") return one("open");
  if (c === ")") return one("close");
  if (c === ",") return one("comma");
  if (c === ";") return one("semicolon");
  if (c === "{") return one("brace_open");
  if (c === "}") return one("brace_close");
  if (c === "#") {
    const end = sticky(ERRORS, text, i);
    if (end > 0) return { token: { kind: "error", start: i, end }, next: end };
    return endsOperand(prev) ? one("op") : { fault: "an unknown error literal" };
  }
  const end = sticky(OPERATOR, text, i);
  return end > 0 ? { token: { kind: "op", start: i, end }, next: end } : null;
}

function refStep(start: number, end: number, prefix: Prefix | null, target: Target): Step {
  return { token: { kind: "ref", start, end, prefix, target }, next: end };
}

/** A sheet prefix and what follows it. */
function prefixed(text: string, i: number): Step | null {
  const p = scanPrefix(text, i);
  if (p === null) return null;
  const t = scanTarget(text, p.end);
  if (t !== null) return refStep(i, t.end, p.prefix, t.target);
  // An add-in's function through another workbook's link: [1]!LUCANET("Ist") (56502.xlsx in POI).
  const book = p.prefix.book !== null && p.prefix.first === null;
  const end = book && isIdentStart(text.charCodeAt(p.end)) ? scanIdent(text, p.end) : -1;
  if (end > 0 && text[end] === "(")
    return { token: { kind: "func", start: i, end, name: text.slice(i, end) }, next: end };
  return { fault: "nothing a reference can name after its sheet" };
}

/** A run of name characters: a function, a table's structured reference, a reference, a boolean or a name. */
function word(text: string, i: number): Step {
  const target = scanTarget(text, i);
  if (target !== null && target.target.kind !== "name" && target.target.kind !== "structured")
    return refStep(i, target.end, null, target.target);
  if (!isIdentStart(text.charCodeAt(i))) return { fault: "a $ that starts no reference" };
  const end = scanIdent(text, i);
  const name = text.slice(i, end);
  if (text[end] === "(") return { token: { kind: "func", start: i, end, name }, next: end };
  if (text[end] === "[") {
    const s = scanStructured(text, end);
    if (s === null) return { fault: "an unclosed structured reference" };
    return refStep(i, s, null, { kind: "structured", table: name, body: text.slice(end, s) });
  }
  if (sticky(BOOL, text, i) === end) return { token: { kind: "bool", start: i, end }, next: end };
  return refStep(i, end, null, { kind: "name", name });
}

function step(text: string, i: number, prev: Token | undefined): Step {
  const space = sticky(SPACE, text, i);
  if (space > 0) return { token: { kind: "space", start: i, end: space }, next: space };
  const c = text.charCodeAt(i);
  if (c === 0x22) {
    const end = scanString(text, i);
    return end < 0
      ? { fault: "an unclosed string" }
      : { token: { kind: "string", start: i, end }, next: end };
  }
  const pre = prefixed(text, i);
  if (pre !== null) return pre;
  if (c === 0x5b) {
    const s = scanStructured(text, i);
    if (s === null) return { fault: "an unclosed bracket" };
    return refStep(i, s, null, { kind: "structured", table: "", body: text.slice(i, s) });
  }
  if (c === 0x24 || isIdentStart(c)) return word(text, i);
  if ((c >= 0x30 && c <= 0x39) || c === 0x2e) {
    const rows = scanTarget(text, i);
    if (rows !== null && rows.target.kind === "rows")
      return refStep(i, rows.end, null, rows.target);
    const end = scanNumber(text, i);
    // A number is never a range's end: "0:5" names no rows.
    if (end < 0 || isIdentPart(text.charCodeAt(end)) || text[end] === ":")
      return { fault: "a malformed number" };
    return { token: { kind: "number", start: i, end }, next: end };
  }
  return punctuation(text, i, prev) ?? { fault: `the character ${JSON.stringify(text[i])}` };
}

/** Parentheses and braces nest, braces hold no braces, and ";" is a row break inside braces only. */
function balanced(list: readonly Token[]): { readonly at: number; readonly why: string } | null {
  let depth = 0;
  let brace = false;
  for (const t of list) {
    if (t.kind === "open") depth++;
    else if (t.kind === "close" && --depth < 0) return { at: t.start, why: "a ) with no (" };
    else if (t.kind === "brace_open") {
      if (brace) return { at: t.start, why: "a { inside an array" };
      brace = true;
    } else if (t.kind === "brace_close") {
      if (!brace) return { at: t.start, why: "a } with no {" };
      brace = false;
    } else if (t.kind === "semicolon" && !brace)
      return { at: t.start, why: "a ; outside an array" };
  }
  if (depth !== 0 || brace) return { at: list.at(-1)?.end ?? 0, why: "an unclosed ( or {" };
  return null;
}

function tokenized(text: string): Tokenized {
  const list: Token[] = [];
  let prev: Token | undefined;
  let i = 0;
  while (i < text.length) {
    const s = step(text, i, prev);
    if ("fault" in s) return { ok: false, at: i, why: s.fault };
    list.push(s.token);
    if (s.token.kind !== "space") prev = s.token;
    i = s.next;
  }
  if (list.length === 0) return { ok: false, at: 0, why: "an empty formula" };
  const fault = balanced(list);
  return fault === null ? { ok: true, tokens: { text, list } } : { ok: false, ...fault };
}

/** The formulas read last. Whatever looks at a workbook reads each formula of it anew, a check some ten times over. */
const known = new Map<string, Tokenized>();
emptiedToo(() => known.clear());
/** More of them than most workbooks hold; a formula's tokens take about a kilobyte. */
const KNOWN = 20_000;

/** Tokens of a formula as the file holds it, or where and why it cannot be read. */
export function tokenizeFormula(text: string): Tokenized {
  const hit = known.get(text);
  if (hit !== undefined) return hit;
  if (known.size >= KNOWN) known.clear();
  const read = tokenized(text);
  known.set(text, read);
  return read;
}
