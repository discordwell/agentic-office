// A line set to both edges of a narrow column has word gaps as wide as those between a table's cells: they part no
// lines. They are all of one width; cells whose words happen to leave such gaps stand under or over other cells.
import type { PlacedChar } from "./lines.ts";

interface Word {
  readonly text: string;
  readonly from: number;
  readonly to: number;
  /** Its last character's place in PDFium's order. */
  readonly last: number;
}

/** How far two gaps of one line may differ, in type sizes, as letters fill their boxes differently. */
const SAME = 0.3;
/** How far cells of one column, or lines set to one edge, start or end apart, in points. */
const ALIGN = 1.5;
/** The least white between two words, and between two cells, in type sizes. */
const SPACE = 0.15;
const CELLS = 1.6;

/** What stands together in a line: its words, or with a wider `space` its cells. */
function pieces(group: readonly PlacedChar[], space: number): Word[] {
  const out: Word[] = [];
  for (const p of group) {
    const last = out.at(-1);
    if (last !== undefined && p.from - last.to < space * p.c.size) out[out.length - 1] = { text: last.text + p.c.ch, from: last.from, to: Math.max(last.to, p.to), last: p.i };
    else out.push({ text: p.c.ch, from: p.from, to: p.to, last: p.i });
  }
  return out;
}

const near = (a: number, b: number): boolean => Math.abs(a - b) <= ALIGN;

/** Whether a line beside fills the room from one word's start to another's end with three words or more, set as text is. */
function filled(line: readonly PlacedChar[], from: number, to: number, size: number): boolean {
  const words = pieces(line, SPACE);
  const [first, last] = [words.findIndex((w) => near(w.from, from)), words.findIndex((w) => near(w.to, to))];
  const gaps = words.slice(first + 1, last + 1).map((w, k) => w.from - (words[first + k]?.to ?? 0));
  const [least, most] = [Math.min(...gaps), Math.max(...gaps)];
  return first >= 0 && last - first >= 2 && (most < CELLS * size || most - least <= SAME * size);
}

/** A word within a sentence, as cells of one word seldom are. */
const small = (w: Word): boolean => /^\p{Ll}{3,}/u.test(w.text);

/**
 * The characters after which a line goes on over a wide gap: two or more gaps of one width follow one another there,
 * and not every word after them stands where a cell of the lines beside does, or two start small; or one gap parts two words that start
 * and end where a line of text beside them does. `beside`: the lines above and below, as close as a paragraph's; with
 * none there is nothing to tell text from cells by, and a wide gap parts.
 */
export function stretched(group: readonly PlacedChar[], beside: readonly (readonly PlacedChar[])[]): ReadonlySet<number> {
  if (beside.length === 0) return new Set();
  const words = pieces(group, SPACE);
  const size = group[0]?.c.size ?? 0;
  const gaps = words.slice(1).map((w, k) => w.from - (words[k]?.to ?? 0));
  const cells = beside.flatMap((g) => pieces(g, CELLS));
  const lined = (w: Word): boolean => cells.some((c) => near(c.from, w.from) || near(c.to, w.to));
  const out = new Set<number>();
  for (let from = 0; from < gaps.length; ) {
    let to = from + 1;
    while (to < gaps.length && Math.abs((gaps[to] ?? 0) - (gaps[from] ?? 0)) <= SAME * size) to++;
    const [first, ...after] = words.slice(from, to + 1);
    const goes =
      after.length >= 2 ? !after.every(lined) || after.filter(small).length >= 2 : beside.some((g) => filled(g, first?.from ?? 0, after[0]?.to ?? 0, size));
    if (goes) words.slice(from, to).forEach((w) => out.add(w.last));
    from = to;
  }
  return out;
}
