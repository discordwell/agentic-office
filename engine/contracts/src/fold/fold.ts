// Look-alike folding (FoldKind): quotes, apostrophes, space kinds, dashes, the ellipsis and invisible characters
// fold to one form, and letter case never does. doc.edit matches `expect` after folding, and search must fold with
// this same table, or search names an occurrence that doc.edit counts differently.
import type { FoldKind, FoldNote } from "../ops.ts";

/** Each row: the characters, what each folds to, and the kind. */
const TABLE: readonly (readonly [string, string, FoldKind])[] = [
  ["\u2018\u201a\u201b\u2032", "'", "quote"],
  ["\u2019\u02bc", "'", "apostrophe"],
  ["\u201c\u201d\u201e\u201f\u2033", '"', "quote"],
  ["\u2010\u2011\u2012\u2013\u2014\u2015\u2212", "-", "dash"],
  [
    "\u00a0\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u202f\u205f\u3000",
    " ",
    "space",
  ],
  ["\u200b\u200c\u200d\u2060\ufeff\u00ad", "", "invisible"],
  ["\u2026", "...", "ellipsis"],
];
const KINDS: ReadonlyMap<string, { readonly to: string; readonly kind: FoldKind }> = new Map(
  // Every character of the table is in the BMP, one UTF-16 unit each.
  TABLE.flatMap(([chars, to, kind]) => chars.split("").map((c) => [c, { to, kind }] as const)),
);

/** What one character folds to, and its kind; null when it folds to itself. */
export function foldChar(c: string): { readonly to: string; readonly kind: FoldKind } | null {
  return KINDS.get(c) ?? null;
}

/** A folded text with, for each of its UTF-16 units, the offset of the source character it came from. */
export interface FoldMap {
  readonly folded: string;
  readonly source: readonly number[];
}

export function foldMap(text: string): FoldMap {
  let folded = "";
  const source: number[] = [];
  for (let i = 0; i < text.length;) {
    const c = String.fromCodePoint(text.codePointAt(i) ?? 0);
    const to = foldChar(c)?.to ?? c;
    for (let k = 0; k < to.length; k++) source.push(i);
    folded += to;
    i += c.length;
  }
  return { folded, source };
}

/** The folded text, and a note for each character that folding changed: what it was and what it became. */
export function foldLookalikes(text: string): {
  readonly folded: string;
  readonly notes: readonly FoldNote[];
} {
  const notes: FoldNote[] = [];
  for (let i = 0; i < text.length;) {
    const c = String.fromCodePoint(text.codePointAt(i) ?? 0);
    const f = foldChar(c);
    if (f !== null) notes.push({ at: i, kind: f.kind, documentChar: c, givenChar: f.to });
    i += c.length;
  }
  return { folded: foldMap(text).folded, notes };
}

/** The source span of the folded span from..to: from its first unit's character through its last unit's. */
export function sourceSpanOf(
  map: FoldMap,
  text: string,
  from: number,
  to: number,
): { readonly from: number; readonly to: number } {
  const start = map.source[from] ?? text.length;
  if (to <= from) return { from: start, to: start };
  const last = map.source[to - 1] ?? start;
  const width = (text.codePointAt(last) ?? 0) > 0xffff ? 2 : 1;
  return { from: start, to: Math.max(start, last + width) };
}

/**
 * Where a document span and the text a caller gave for it differ only by look-alikes: one note per document character
 * that is not the given one. The two must fold equal; a pair that does not gives no notes.
 */
export function foldDifferences(document: string, given: string): readonly FoldNote[] {
  const d = foldMap(document);
  const g = foldMap(given);
  if (d.folded !== g.folded) return [];
  const notes: FoldNote[] = [];
  const seen = new Set<number>();
  const charAt = (text: string, at: number): string =>
    String.fromCodePoint(text.codePointAt(at) ?? 0);
  for (let k = 0; k < d.folded.length; k++) {
    const at = d.source[k] ?? 0;
    const dc = charAt(document, at);
    const gc = charAt(given, g.source[k] ?? 0);
    if (dc === gc || seen.has(at)) continue;
    seen.add(at);
    notes.push({
      at,
      kind: foldChar(dc)?.kind ?? foldChar(gc)?.kind ?? "quote",
      documentChar: dc,
      givenChar: gc,
    });
  }
  // A document character that folds away (zero width, soft hyphen) has no folded unit to compare.
  for (let i = 0; i < document.length; i++) {
    const f = foldChar(document.charAt(i));
    if (f?.to === "" && !seen.has(i))
      notes.push({ at: i, kind: f.kind, documentChar: document.charAt(i), givenChar: "" });
  }
  return notes.sort((a, b) => a.at - b.at);
}
