// A table read from the rules drawn round its cells: each closed box of the page's lines (core/pdf/read/cells.ts) is a
// cell, over as many rows and columns as the boxes beside it part it into, and a word is of the box it stands in. A
// table ruled only in part, round its columns but not its rows, is left for its words' places to say (columned.ts).
import type { Rect } from "@agentic-office/types";
import { cellsOf } from "../../core/pdf/read/cells.ts";
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { baselines, standingOf } from "../word-from-pdf/grid.ts";
import { FIGURE, type Word } from "../word-from-pdf/rows.ts";
import { isTable, withoutBlanks, type RawTable } from "./raw.ts";

/** Two boxes' sides this near are one line, in points. */
const ONE_LINE = 2;

const inside = (w: Word, base: number, r: Rect): boolean => {
  const [x, y] = [(w.x0 + w.x1) / 2, base - 0.3 * w.size];
  return x > r.x0 && x < r.x1 && y > r.top && y < r.bottom;
};

/** The places of the boxes' sides, each once, in order. */
function sides(values: readonly number[]): number[] {
  const out: number[] = [];
  for (const v of [...values].sort((a, b) => a - b)) if (v - (out.at(-1) ?? -Infinity) > ONE_LINE) out.push(v);
  return out;
}

const place = (at: readonly number[], v: number): number => {
  const near = at.map((a) => Math.abs(a - v));
  return near.indexOf(Math.min(...near));
};

/** The boxes that touch one another from a first one on, as a table's do. */
export function touching(first: readonly Rect[], all: readonly Rect[]): Rect[] {
  const out = [...first];
  const left = new Set(all.filter((b) => !out.includes(b)));
  const meet = (a: Rect, b: Rect): boolean =>
    a.x0 <= b.x1 + ONE_LINE && b.x0 <= a.x1 + ONE_LINE && a.top <= b.bottom + ONE_LINE && b.top <= a.bottom + ONE_LINE;
  for (let k = 0; k < out.length; k++)
    for (const b of left)
      if (meet(out[k] as Rect, b)) {
        out.push(b);
        left.delete(b);
      }
  return out;
}

/** Whether a box's words stand as figures one under another: rows that no rule parts. */
function stacked(words: readonly { readonly word: Word; readonly base: number }[]): boolean {
  const lines = new Map<number, string>();
  for (const { word, base } of words) {
    const y = Math.round(base);
    lines.set(y, `${lines.get(y) ?? ""} ${word.line.text.slice(word.from, word.to)}`.trim());
  }
  return [...lines.values()].filter((t) => FIGURE.test(t)).length > 1;
}

/** Whether words of a line are a sentence's that runs on over a rule: no further apart than its others, and not both figures. */
const runsOn = (a: Word | undefined, b: Word): boolean => {
  if (a === undefined || a.line.base !== b.line.base || b.x0 - a.x1 > 0.33 * b.size || b.x0 < a.x1) return false;
  return !(FIGURE.test(a.line.text.slice(a.from, a.to)) || FIGURE.test(b.line.text.slice(b.from, b.to)));
};

/** The lines of a page's table as its ruled boxes hold them; null where a word among them stands in none, or words run on from one into the next. */
export function boxedTable(lines: readonly TextLine[], page: PageModel, n: number): RawTable | null {
  if (lines.some((l) => l.dir !== 0)) return null;
  const rows = baselines(lines);
  // A box may hold columns no rule parts.
  const standing = standingOf(rows, page.strokes);
  if (standing !== null && !standing.ruled && standing.rules.length > 0) return null;
  const words = rows.flatMap((r) => r.words.map((word) => ({ word, base: word.line.base })));
  const boxes = cellsOf(page.strokes);
  const boxOf = new Map(words.map((w) => [w, boxes.find((b) => inside(w.word, w.base, b))]));
  if (words.some((w, k) => k > 0 && boxOf.get(w) !== boxOf.get(words[k - 1] as (typeof words)[number]) && runsOn(words[k - 1]?.word, w.word))) return null;
  const holding = [...new Set(words.flatMap((w) => boxOf.get(w) ?? []))];
  if (holding.length < 4) return null;
  const all = touching([holding[0] as Rect], boxes);
  const [top, bottom] = [Math.min(...all.map((b) => b.top)), Math.max(...all.map((b) => b.bottom))];
  // Words over or under the boxes, as a caption the reader took for the table's, are none of its cells.
  const its = words.filter((w) => w.base > top && w.base - w.word.size < bottom);
  const held = new Map<Rect, typeof its>(all.map((b) => [b, []]));
  for (const w of its) {
    const box = held.get(boxOf.get(w) as Rect);
    if (box === undefined) return null;
    box.push(w);
  }
  const [xs, ys] = [sides(all.flatMap((b) => [b.x0, b.x1])), sides(all.flatMap((b) => [b.top, b.bottom]))];
  const cells = all.map((b) => {
    const mine = held.get(b) ?? [];
    const [col, row] = [place(xs, b.x0), place(ys, b.top)];
    return { row, col, rows: Math.max(1, place(ys, b.bottom) - row), cols: Math.max(1, place(xs, b.x1) - col), mine };
  });
  if (cells.some((c) => stacked(c.mine))) return null;
  const read = cells.map(({ mine, ...c }) => ({ ...c, words: mine.map((w) => ({ ...w.word, page: n })) }));
  if (!isTable(read)) return null;
  return withoutBlanks({
    page: n,
    last: n,
    rows: ys.length - 1,
    cols: xs.length - 1,
    cells: read,
    head: null,
    caption: "",
    lines: new Set(its.map((w) => w.word.line)),
    doubts: [],
    across: false,
    ruled: true,
    part: null,
  });
}
