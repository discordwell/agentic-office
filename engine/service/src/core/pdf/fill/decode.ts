// An appearance stream read back through its font's encoding: the text each show operator draws, where its run
// starts, in the stream's own space. A reader check reads /V only, so the drawing is held to
// the value here: whitespace aside, the runs must spell what the field shows, and a comb's runs must each hold one
// character inside its own cell.
import type { DrawFont } from "./fonts.ts";

export interface DrawnRun {
  readonly text: string;
  readonly x: number;
  readonly y: number;
}
export type Token =
  | { readonly t: "num"; readonly v: number }
  | { readonly t: "str"; readonly v: Uint8Array }
  | { readonly t: "name"; readonly v: string }
  | { readonly t: "op"; readonly v: string }
  | { readonly t: "array"; readonly v: readonly Token[] };
type Lexed = { readonly token: Token | "open" | "close" | null; readonly end: number };

const WHITE = new Set([0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]);
const DELIM = new Set([0x28, 0x29, 0x3c, 0x3e, 0x5b, 0x5d, 0x7b, 0x7d, 0x2f, 0x25]);
const ESCAPES: Readonly<Record<string, number>> = { n: 10, r: 13, t: 9, b: 8, f: 12 };
const latin1 = (b: Uint8Array): string => new TextDecoder("latin1").decode(b);

/** One escape after a backslash at `i`: its byte (or null for a line continuation) and how many bytes it took. */
function escaped(data: Uint8Array, i: number): { byte: number | null; size: number } {
  const oct = /^[0-7]{1,3}/u.exec(latin1(data.subarray(i + 1, i + 4)));
  if (oct !== null) return { byte: Number.parseInt(oct[0], 8) & 0xff, size: 1 + oct[0].length };
  const next = String.fromCharCode(data[i + 1] ?? 0);
  if (next === "\r" || next === "\n") return { byte: null, size: 2 };
  return { byte: ESCAPES[next] ?? next.charCodeAt(0), size: 2 };
}

function literal(data: Uint8Array, start: number): Lexed {
  const out: number[] = [];
  let depth = 1;
  let i = start + 1;
  while (i < data.length) {
    const c = data[i] ?? 0;
    if (c === 0x5c) {
      const e = escaped(data, i);
      if (e.byte !== null) out.push(e.byte);
      i += e.size;
      continue;
    }
    i++;
    depth += c === 0x28 ? 1 : c === 0x29 ? -1 : 0;
    if (depth === 0) break;
    out.push(c);
  }
  return { token: { t: "str", v: Uint8Array.from(out) }, end: i };
}

function hex(data: Uint8Array, start: number): Lexed {
  const close = data.indexOf(0x3e, start);
  const end = close < 0 ? data.length : close;
  const digits = latin1(data.subarray(start + 1, end)).replace(/\s/gu, "");
  const even = digits.length % 2 === 0 ? digits : `${digits}0`;
  const out = new Uint8Array(even.length / 2);
  for (let k = 0; k < out.length; k++) out[k] = Number.parseInt(even.slice(k * 2, k * 2 + 2), 16);
  return { token: { t: "str", v: out }, end: end + 1 };
}

function word(data: Uint8Array, start: number): { text: string; end: number } {
  let i = start;
  while (i < data.length && !WHITE.has(data[i] ?? 0) && !DELIM.has(data[i] ?? 0)) i++;
  return { text: latin1(data.subarray(start, i)), end: i };
}

function bareWord(data: Uint8Array, i: number): Lexed {
  const w = word(data, i);
  const n = Number(w.text);
  const token: Token =
    w.text !== "" && Number.isFinite(n) ? { t: "num", v: n } : { t: "op", v: w.text };
  return { token, end: Math.max(w.end, i + 1) };
}

/** The token at `i`; dictionary brackets (a marked-content property list's) are skipped. */
function lex(data: Uint8Array, i: number): Lexed {
  const c = data[i] ?? 0;
  const pair = c === data[i + 1] && (c === 0x3c || c === 0x3e);
  if (WHITE.has(c) || pair) return { token: null, end: i + (pair ? 2 : 1) };
  if (c === 0x25) {
    let end = i;
    while (end < data.length && data[end] !== 0x0a && data[end] !== 0x0d) end++;
    return { token: null, end };
  }
  if (c === 0x28) return literal(data, i);
  if (c === 0x3c) return hex(data, i);
  if (c === 0x5b) return { token: "open", end: i + 1 };
  if (c === 0x5d) return { token: "close", end: i + 1 };
  if (c === 0x2f) {
    const w = word(data, i + 1);
    return { token: { t: "name", v: w.text }, end: w.end };
  }
  return DELIM.has(c) ? { token: null, end: i + 1 } : bareWord(data, i);
}

function tokens(data: Uint8Array): Token[] {
  const stack: Token[][] = [[]];
  for (let i = 0; i < data.length;) {
    const { token, end } = lex(data, i);
    i = end;
    if (token === "open") stack.push([]);
    else if (token === "close" && stack.length > 1) {
      const items = stack.pop() ?? [];
      stack.at(-1)?.push({ t: "array", v: items });
    } else if (token !== null && token !== "close") stack.at(-1)?.push(token);
  }
  return stack[0] ?? [];
}

function decodeBytes(font: DrawFont | null, bytes: Uint8Array): string {
  if (font === null) return "";
  let out = "";
  const step = font.twoByte ? 2 : 1;
  for (let i = 0; i + step - 1 < bytes.length; i += step) {
    const code = step === 2 ? ((bytes[i] ?? 0) << 8) | (bytes[i + 1] ?? 0) : (bytes[i] ?? 0);
    out += font.char(code) ?? "�";
  }
  return out;
}

const shownBy = (t: Token): Uint8Array[] =>
  t.t === "str" ? [t.v] : t.t === "array" ? t.v.flatMap(shownBy) : [];
const SHOW = new Set(["Tj", "TJ", "'", '"']);

interface TextState {
  font: DrawFont | null;
  x: number;
  y: number;
  leading: number;
}

/** What one text operator does to the state. */
function operate(
  s: TextState,
  op: string,
  operands: readonly Token[],
  fontNamed: (name: string) => DrawFont | null,
): void {
  const n = operands.flatMap((t) => (t.t === "num" ? [t.v] : []));
  switch (op) {
    case "BT":
      s.x = 0;
      s.y = 0;
      return;
    case "Tf": {
      const name = operands.find((o) => o.t === "name");
      s.font = name?.t === "name" ? fontNamed(name.v) : null;
      return;
    }
    case "Tm":
      s.x = n[4] ?? 0;
      s.y = n[5] ?? 0;
      return;
    case "TD":
      s.leading = -(n[1] ?? 0);
      s.x += n[0] ?? 0;
      s.y += n[1] ?? 0;
      return;
    case "Td":
      s.x += n[0] ?? 0;
      s.y += n[1] ?? 0;
      return;
    case "TL":
      s.leading = n[0] ?? 0;
      return;
    case "T*":
    case "'":
    case '"':
      s.y -= s.leading;
      return;
    default:
      return;
  }
}

/** Every run the stream draws, in order; `fontNamed` gives the font a Tf names. */
export function drawnRuns(
  data: Uint8Array,
  fontNamed: (name: string) => DrawFont | null,
): DrawnRun[] {
  const out: DrawnRun[] = [];
  const s: TextState = { font: null, x: 0, y: 0, leading: 0 };
  let operands: Token[] = [];
  for (const t of tokens(data)) {
    if (t.t !== "op") {
      operands.push(t);
      continue;
    }
    operate(s, t.v, operands, fontNamed);
    if (SHOW.has(t.v)) {
      const text = operands
        .flatMap(shownBy)
        .map((b) => decodeBytes(s.font, b))
        .join("");
      out.push({ text, x: s.x, y: s.y });
    }
    operands = [];
  }
  return out;
}

const squeeze = (s: string): string => s.replace(/\s+/gu, "");

/** Why the runs do not show `shown`, or null when they do. `cells`: a comb's cell width and count. */
export function drawingProblem(
  runs: readonly DrawnRun[],
  shown: string,
  cells: { readonly width: number; readonly count: number } | null,
): string | null {
  const drawn = runs.map((r) => r.text).join("");
  if (squeeze(drawn) !== squeeze(shown))
    return `the appearance draws ${JSON.stringify(drawn)}, not ${JSON.stringify(shown)}`;
  if (cells === null) return null;
  const off = runs.findIndex(
    (r, i) =>
      Array.from(r.text).length > 1 ||
      // A letter wider than a narrow cell stands over both its sides.
      r.x < (i - 1) * cells.width ||
      r.x > (i + 1) * cells.width + 0.01,
  );
  return off < 0 ? null : `cell ${off + 1} of the comb does not hold its one character`;
}

/**
 * An appearance stream's drawing without its /Tx marked content: the widget's own background and border, which a new
 * value keeps. Null when the stream draws text outside such a section, or opens one it never closes.
 */
export function frameOf(data: Uint8Array): Uint8Array | null {
  const ts = tokensOf(data);
  let tx = -1;
  let depth = 0;
  let cut: readonly [number, number] | null = null;
  for (const [k, t] of ts.entries()) {
    const prev = ts[k - 1];
    if (tx >= 0 && cut === null) {
      if (t.op === "BMC" || t.op === "BDC") depth++;
      else if (t.op === "EMC" && --depth === 0) cut = [tx, t.end];
    } else if (t.op === "BMC" && prev?.name === "Tx" && cut === null) [tx, depth] = [prev.at, 1];
    else if (t.op === "BT") return null;
  }
  if (tx >= 0 && cut === null) return null;
  if (cut === null) return data;
  const out = new Uint8Array(data.length - (cut[1] - cut[0]));
  out.set(data.subarray(0, cut[0]));
  out.set(data.subarray(cut[1]), cut[0]);
  return out;
}

interface Placed {
  readonly op: string | null;
  readonly name: string | null;
  readonly at: number;
  readonly end: number;
}

/** A content stream's operators and names in order, each with where it starts and ends. */
function tokensOf(data: Uint8Array): Placed[] {
  const out: Placed[] = [];
  for (let i = 0; i < data.length;) {
    const at = i;
    const { token, end } = lex(data, i);
    i = end;
    if (token === null || token === "open" || token === "close") continue;
    out.push({
      op: token.t === "op" ? token.v : null,
      name: token.t === "name" ? token.v : null,
      at,
      end,
    });
  }
  return out;
}

/** A token of a content stream with where it starts and ends: an array is one token. */
export interface PlacedToken {
  readonly token: Token;
  readonly at: number;
  readonly end: number;
}

/** Where an inline image's data ends: at the EI that stands between white space after its ID. */
function inlineImageEnd(data: Uint8Array, from: number): number {
  for (let k = from + 1; k + 1 < data.length; k++)
    if (
      data[k] === 0x45 &&
      data[k + 1] === 0x49 &&
      WHITE.has(data[k - 1] ?? 0) &&
      (k + 2 >= data.length || WHITE.has(data[k + 2] ?? 0) || DELIM.has(data[k + 2] ?? 0))
    )
      return k;
  return data.length;
}

/** A content stream's tokens in order, each array whole; an inline image's data is skipped, not read as tokens. */
export function placedTokens(data: Uint8Array): PlacedToken[] {
  const out: PlacedToken[] = [];
  const open: { items: Token[]; at: number }[] = [];
  for (let i = 0; i < data.length;) {
    const at = i;
    const { token, end } = lex(data, i);
    i = end;
    if (token === "open") open.push({ items: [], at });
    else if (token === "close") {
      const done = open.pop();
      const array: Token | null = done === undefined ? null : { t: "array", v: done.items };
      if (array === null || done === undefined) continue;
      const outer = open.at(-1);
      if (outer === undefined) out.push({ token: array, at: done.at, end });
      else outer.items.push(array);
    } else if (token !== null) {
      const outer = open.at(-1);
      if (outer !== undefined) outer.items.push(token);
      else out.push({ token, at, end });
      if (token.t === "op" && token.v === "ID") i = inlineImageEnd(data, i);
    }
  }
  return out;
}
