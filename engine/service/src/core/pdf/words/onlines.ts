// An edit of a block's text on the lines that print it: for each line the letters it replaces and what stands there
// now. Words that run over a line's end are given to its lines word for word, so no line takes another's words.
import type { EngineChar } from "../read/index.ts";
import type { Edit } from "./diff.ts";
import type { DrawnGlyph } from "./drawn.ts";
import type { PrintedBlock } from "./printed.ts";

/** A letter of a printed line: its character, the glyphs that draw it, its units in the block's text. */
export interface Letter {
  readonly i: number;
  readonly c: EngineChar;
  readonly glyphs: readonly DrawnGlyph[];
  readonly from: number;
  readonly to: number;
  /** The first of a word. */
  readonly starts: boolean;
}
export interface PrintedLine {
  readonly line: number;
  readonly letters: readonly Letter[];
}
/**
 * Letters `a` up to `b` of a line, none for words put in before `a`, and the text in their place. `opens` and `shuts`:
 * the blank before them, or after, is replaced with them.
 */
export interface LineEdit {
  readonly a: number;
  readonly b: number;
  readonly opens: boolean;
  readonly shuts: boolean;
  /** Put in before the letter `a` as a part of its word, and not after the one before it. */
  readonly leads?: true;
  readonly text: string;
}

export function printedLines(
  b: PrintedBlock,
  chars: readonly EngineChar[],
  glyphs: readonly (readonly DrawnGlyph[])[],
): PrintedLine[] {
  const lines = new Map<number, Letter[]>();
  for (let u = 0; u < b.at.length; u++) {
    const p = b.at[u];
    const c = p == null ? undefined : chars[p.i];
    if (p == null || c === undefined) continue;
    const from = u;
    while (b.at[u + 1]?.i === p.i) u++;
    const starts = b.at[from - 1] == null || b.at[from - 1]?.line !== p.line;
    const letter = { i: p.i, c, glyphs: glyphs[p.i] ?? [], from, to: u + 1, starts };
    lines.set(p.line, [...(lines.get(p.line) ?? []), letter]);
  }
  return [...lines].map(([line, letters]) => ({ line, letters }));
}

const wordsOf = (s: string): string[] => s.split(/\s+/u).filter((w) => w !== "");

/** An edit of words on several lines as one a line: each line's words by its count of the old ones, the last the rest. */
function apart(text: string, e: Edit, lines: readonly PrintedLine[]): Edit[] {
  const now = wordsOf(e.text);
  const spans = lines.flatMap((l) => {
    const on = l.letters.filter((x) => x.from >= e.from && x.to <= e.to);
    const [first, last] = [on[0], on.at(-1)];
    return first === undefined || last === undefined ? [] : [{ from: first.from, to: last.to }];
  });
  let k = 0;
  return spans.map((s, n) => {
    const count = wordsOf(text.slice(s.from, s.to)).length;
    const take = n === spans.length - 1 ? now.slice(k) : now.slice(k, k + count);
    k += count;
    return { ...s, text: take.join(" ") };
  });
}

/** The line an edit that replaces no letter puts its words on, and the letter they stand before. */
function putIn(e: Edit, lines: readonly PrintedLine[]): { line: PrintedLine; at: number; leads: boolean } | null {
  const after = e.text.startsWith(" ");
  for (const line of lines) {
    const next = line.letters.findIndex((x) => x.from === e.to);
    const last = line.letters.findIndex((x) => x.to === e.from);
    if (last >= 0 && (after || next === last + 1 || next < 0)) return { line, at: last + 1, leads: false };
    if (next >= 0 && !after) return { line, at: next, leads: !e.text.endsWith(" ") };
  }
  return null;
}

/** The edits of a block's text by line; null where one names no letter of it. */
export function editsByLine(
  text: string,
  edits: readonly Edit[],
  lines: readonly PrintedLine[],
): Map<PrintedLine, LineEdit[]> | null {
  const out = new Map<PrintedLine, LineEdit[]>();
  const put = (l: PrintedLine, e: LineEdit): void => {
    out.set(l, [...(out.get(l) ?? []), e]);
  };
  const one = (e: Edit): boolean => {
    const on = lines.filter((l) => l.letters.some((x) => x.from >= e.from && x.to <= e.to));
    const [line, more] = on;
    if (more !== undefined) return apart(text, e, on).every(one);
    if (line === undefined) {
      const p = putIn(e, lines);
      if (p !== null) put(p.line, { a: p.at, b: p.at, opens: e.text.startsWith(" "), shuts: e.text.endsWith(" "), ...(p.leads ? { leads: true } : {}), text: e.text.trim() });
      return p !== null;
    }
    let a = line.letters.findIndex((x) => x.from >= e.from);
    let b = line.letters.findLastIndex((x) => x.to <= e.to) + 1;
    let now = e.text;
    // One glyph draws the letters of a ligature: all of them are drawn anew.
    const joined = (k: number): boolean =>
      line.letters[k]?.glyphs[0] !== undefined && line.letters[k]?.glyphs[0] === line.letters[k - 1]?.glyphs[0];
    for (; joined(a); a--) now = `${line.letters[a - 1]?.c.ch ?? ""}${now}`;
    for (; joined(b); b++) now = `${now}${line.letters[b]?.c.ch ?? ""}`;
    put(line, {
      a,
      b,
      opens: /^\s/u.test(text.slice(e.from, e.to)),
      shuts: /\s$/u.test(text.slice(e.from, e.to)),
      text: now.trim(),
    });
    return true;
  };
  return edits.every(one) ? out : null;
}
