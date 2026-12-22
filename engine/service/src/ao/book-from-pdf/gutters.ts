// The columns of a table set close, where the room between two cells is no more than a space between two words: a strip
// down the table that no row's words stand in, or hardly any's, parts two columns. One as narrow as a space parts
// them only where each side has a heading of its own, or, with no heading, where figures stand beside it and the words
// on both sides are not one cell's: a date's, a number's with its unit, a word said on every row ("Plot 1", "Plot 2").
import { FIGURE, type Row, type Word } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { dayOf } from "./day.ts";
import { wordsText } from "./kinds.ts";

const isValue = (text: string): boolean => FIGURE.test(text.replace(/\s/gu, "")) || dayOf(text) !== null;

/** Whether a line stands beside one with this baseline, not under it: nearer than two lines of one cell are set. */
export const beside = (base: number, line: Pick<Row, "base" | "size">): boolean => line.base - base < 0.85 * line.size;

/** Rows with those that stand beside one another as one: a cell of two lines beside a cell of one. */
export function besideRows(rows: readonly Row[]): Row[] {
  const out: Row[] = [];
  for (const r of rows) {
    const last = out.at(-1);
    if (last === undefined || !beside(last.base, r)) out.push(r);
    else out[out.length - 1] = { ...last, base: r.base, bottom: Math.max(last.bottom, r.bottom), words: [...last.words, ...r.words] };
  }
  return out;
}

/** The strips of a table that more than `few` rows' words stand in, left to right. */
function strips(rows: readonly Row[], few: number): Span[] {
  const ends = rows.flatMap((r) => r.words.flatMap((w) => [{ x: w.x0, by: 1 }, { x: w.x1, by: -1 }])).sort((a, b) => a.x - b.x || b.by - a.by);
  const out: { x0: number; x1: number }[] = [];
  let [held, from] = [0, 0];
  for (const e of ends) {
    if (e.by > 0 && held === few) from = e.x;
    held += e.by;
    if (e.by < 0 && held === few) out.push({ x0: from, x1: e.x });
  }
  return out;
}

const middle = (s: Span): number => (s.x0 + s.x1) / 2;
const within = (r: Row, s: Span): Word[] => r.words.filter((w) => middle(w) >= s.x0 && middle(w) <= s.x1);

const MONTH = /^(?:jan|feb|mar|apr|may|june?|july?|aug|sept?|oct|nov|dec)[a-z]*\.?$/iu;

/** Whether the words on both sides of a narrow strip read as one cell's on most rows. */
function oneCell(both: readonly (readonly [string, string])[]): boolean {
  const most = (test: (l: string, r: string) => boolean): boolean => both.filter(([l, r]) => test(l, r)).length >= 0.6 * both.length;
  const [first] = both;
  const same = (k: 0 | 1): boolean => both.length > 1 && !isValue(first?.[k] ?? "") && both.every((b) => b[k] === first?.[k]);
  return (
    same(0) ||
    same(1) ||
    most((l, r) => /^[-(]?\d{1,3}(?: \d{3})*$/u.test(l) && /^\d{3}(?:[.,]\d+)?\)?$/u.test(r)) ||
    most((l, r) => MONTH.test(l) && /^\d{4}$/u.test(r)) ||
    most((l, r) => isValue(l) && /^\p{L}{1,5}\.?$/u.test(r))
  );
}

/** Whether two strips are two columns, by the rows whose words stand in both and by the headings over them. */
function apart(a: Span, b: Span, strip: readonly Span[], body: readonly Row[], heads: readonly Row[], size: number): boolean {
  const both = body
    .map((r) => [wordsText(within(r, a)), wordsText(within(r, b))] as const)
    .filter(([l, r]) => l !== "" && r !== "");
  const most = (test: (l: string, r: string) => boolean): boolean => both.filter(([l, r]) => test(l, r)).length >= 0.6 * both.length;
  // A date's day and its month, a sign and its figure are one cell's words however far they stand.
  if (both.length > 0 && most((l, r) => dayOf(`${l} ${r}`) !== null || !/[\p{L}\p{N}]/u.test(l) || !/[\p{L}\p{N}]/u.test(r))) return false;
  if (b.x0 - a.x1 >= 0.8 * size) return true;
  // The last word of one long cell stands alone beside a strip as well.
  const held = (s: Span): number => body.filter((r) => within(r, s).length > 0).length;
  if (Math.min(held(a), held(b)) < Math.min(2, body.length)) return false;
  const headed = (s: Span): boolean =>
    heads.some((r) =>
      r.words.some((w) => {
        const far = strip.map((o) => Math.max(0, o.x0 - w.x1, w.x0 - o.x1) * 1000 + Math.abs(w.x0 - o.x0));
        const under = strip[far.indexOf(Math.min(...far))];
        return under !== undefined && under.x0 >= s.x0 && under.x1 <= s.x1;
      }),
    );
  if (heads.length > 0) return headed(a) && headed(b);
  return !oneCell(both) && most((l, r) => isValue(l) || isValue(r)) && (body.length >= 4 || b.x0 - a.x1 >= 0.36 * size);
}

/** The columns the empty strips of some rows part, `heads` the rows over them; null for fewer than two. */
export function gutterColumns(body: readonly Row[], heads: readonly Row[]): Span[] | null {
  const size = body[0]?.size ?? 10;
  const all = strips(body, body.length >= 10 ? Math.floor(body.length / 10) : 0);
  const parts: Span[] = [];
  for (const s of all) {
    const last = parts.at(-1);
    if (last !== undefined && s.x0 - last.x1 < 0.12 * size) parts[parts.length - 1] = { x0: last.x0, x1: s.x1 };
    else parts.push(s);
  }
  const out: Span[] = [];
  for (const s of parts) {
    const last = out.at(-1);
    if (last !== undefined && !apart(last, s, parts, body, heads, size)) out[out.length - 1] = { x0: last.x0, x1: s.x1 };
    else out.push(s);
  }
  return out.length < 2 ? null : out;
}

/** The column of each of a line's words, the one it stands in or is nearest to; null where one stands across two. */
export function inGutters(words: readonly Word[], spans: readonly Span[]): number[] | null {
  const shared = words.map((w) => spans.map((s) => Math.min(s.x1, w.x1) - Math.max(s.x0, w.x0)));
  const across = shared.some((o, k) => o.filter((v) => v > 0.25 * Math.max(1, (words[k]?.x1 ?? 0) - (words[k]?.x0 ?? 0))).length > 1);
  return across ? null : shared.map((o) => o.indexOf(Math.max(...o)));
}
