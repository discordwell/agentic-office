// A part that is mostly one long list, a worksheet with its rows, as the text before the first item, the items in
// pieces, and the text after the last. A write makes anew the pieces it reaches. The others are the same objects in the
// next draft, with what was read of them and as they were packed, so a change costs what it changes and not the part.
import { attributesOf, childElements, elementRange, localName, tagName } from "./access.ts";
import { decodeAttribute } from "./escape.ts";
import { TOKEN, tokenizeInside, type XmlTokens } from "./tokenize.ts";

/** So many pieces back: a save goes through some five states before its file is there. */
const KIN = 8;
const NO_KIN: readonly WeakRef<TextPiece>[] = [];

/** Whole items in a row, with what stands between them: a stretch of the text they were read in, or a text of its own. */
export class TextPiece {
  readonly source: string;
  readonly from: number;
  readonly to: number;
  /** Of a piece made of one that is well formed: the texts put in place of whole elements of it, or between them. */
  readonly put: readonly string[] | null;
  /** The pieces that stood in its place before it, the last first, for as long as something else holds them. */
  readonly kin: readonly WeakRef<TextPiece>[];

  constructor(source: string, from = 0, to: number = source.length, was: TextPiece | null = null, put: readonly string[] | null = null) {
    this.source = source;
    this.from = from;
    this.to = to;
    this.put = put;
    this.kin = was === null ? NO_KIN : [new WeakRef(was), ...was.kin].slice(0, KIN);
  }

  get text(): string {
    return this.source.slice(this.from, this.to);
  }

  get length(): number {
    return this.to - this.from;
  }

  isLike(source: string, at: number): boolean {
    return at >= 0 && source.startsWith(this.text, at);
  }
}

export interface Pieced {
  /** Up to the first item: the list's start tag is its end, or the whole list where it is closed in one tag. */
  readonly head: string;
  readonly pieces: readonly TextPiece[];
  /** From the list's end tag on. */
  readonly tail: string;
}

export const joined = (p: Pieced): string => p.head + p.pieces.map((x) => x.text).join("") + p.tail;

/** So much text a piece, about: some hundred rows, or a thousand cells. */
const SIZE = 1 << 16;
const START = /<((?:[A-Za-z_][\w.-]*:)?)sheetData\s*>/gu;
/** The items' tag may go on so. */
const AFTER = new Set([0x20, 0x3e, 0x2f, 0x09, 0x0a, 0x0d]);

/** Pieces of `source` from `from` to `to`, each but the first from an item's start tag on. `was`: the piece that stood there. */
function cut(source: string, from: number, to: number, item: string, was: TextPiece | null = null): TextPiece[] {
  const out: TextPiece[] = [];
  let at = from;
  while (at < to) {
    let next = source.indexOf(item, at + SIZE);
    while (next >= 0 && next < to && !AFTER.has(source.charCodeAt(next + item.length))) next = source.indexOf(item, next + 1);
    const end = next < 0 || next >= to ? to : next;
    out.push(new TextPiece(source, at, end, was));
    at = end;
  }
  return out;
}

/**
 * A worksheet's text in pieces, by the look of it: whoever reads a piece finds out whether it holds rows whole. Null
 * where the look may deceive, or there are no rows.
 */
export function piecesOf(source: string): Pieced | null {
  START.lastIndex = 0;
  const start = START.exec(source);
  if (start === null) return null;
  const from = start.index + start[0].length;
  const prefix = start[1] ?? "";
  const to = source.lastIndexOf(`</${prefix}sheetData`);
  if (to < from) return null;
  const [head, tail] = [source.slice(0, from), source.slice(to)];
  return head.includes("<!") || tail.includes("<!") ? null : { head, pieces: cut(source, from, to, `<${prefix}row`), tail };
}

/** The same of tokens, all rows in one piece: for a part whose look says nothing. Null where it has no <sheetData>. */
export function pieceOf(t: XmlTokens): Pieced | null {
  const list = childElements(t, t.root).find((k) => localName(tagName(t, k)) === "sheetData");
  if (list === undefined) return null;
  const r = elementRange(t, list);
  if (t.kind[list] === TOKEN.empty) return { head: t.source.slice(0, r.to), pieces: [], tail: t.source.slice(r.to) };
  const [from, to] = [t.start[list + 1] ?? r.to, t.start[t.pair[list] ?? list] ?? r.to];
  return { head: t.source.slice(0, from), pieces: from === to ? [] : [new TextPiece(t.source, from, to)], tail: t.source.slice(to) };
}

/** So much of an item's start says which it is. */
const NAMING = 40;

/** `now` with each piece that `was` has too as that very piece, and each other one made of the piece in whose place it stands. */
export function sharing(now: Pieced, was: Pieced): Pieced {
  const source = now.pieces[0]?.source;
  if (source === undefined || now.pieces.some((p) => p.source !== source)) return now;
  let [from, to] = [now.pieces[0]?.from ?? 0, now.pieces.at(-1)?.to ?? 0];
  const item = /<[^\s/>]+/u.exec(source.slice(from, from + 200))?.[0];
  if (item === undefined) return now;
  let b = was.pieces.length;
  for (let p = was.pieces[b - 1]; b > 0 && p !== undefined && p.length <= to - from && p.isLike(source, to - p.length); p = was.pieces[--b - 1]) to -= p.length;
  const middle: TextPiece[] = [];
  for (let k = 0; k < b && from < to; k++) {
    const p = was.pieces[k] as TextPiece;
    if (p.length <= to - from && p.isLike(source, from)) {
      middle.push(p);
      from += p.length;
      continue;
    }
    // What stands before the item that the next piece began with stands in this one's place.
    const next = k + 1 < b ? was.pieces[k + 1] : undefined;
    const name = next === undefined ? "" : /^[^>]*?\br="\d+"/u.exec(next.source.slice(next.from, next.from + NAMING))?.[0];
    const end = next === undefined ? to : name === undefined ? -1 : source.indexOf(name, from);
    if (end < 0 || end > to) continue;
    for (const x of cut(source, from, end, item, p)) middle.push(x);
    from = end;
  }
  if (from < to) for (const x of cut(source, from, to, item)) middle.push(x);
  return { ...now, pieces: [...middle, ...was.pieces.slice(b)] };
}

/** The prefixes bound inside an element. */
export function boundRound(t: XmlTokens, el: number): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (let e = el; e >= 0; e = t.parent[e] ?? -1)
    for (const a of attributesOf(t, e)) {
      const prefix = a.name === "xmlns" ? "" : a.name.startsWith("xmlns:") ? a.name.slice(6) : null;
      if (prefix !== null && !out.has(prefix)) out.set(prefix, decodeAttribute(a.raw));
    }
  return out;
}

/** A piece's tokens, each item's parent -1; null where it holds no items whole. */
export const pieceTokens = (p: TextPiece, bound: ReadonlyMap<string, string>): XmlTokens | null => tokenizeInside(p.text, bound);

/** The elements of a piece that stand in no other. */
export function topElements(t: XmlTokens): number[] {
  const out: number[] = [];
  for (let i = 0; i < t.count; i++) {
    if (t.kind[i] !== TOKEN.start && t.kind[i] !== TOKEN.empty) continue;
    out.push(i);
    i = t.pair[i] ?? i;
  }
  return out;
}
