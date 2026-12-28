// Words a table's columns break inside themselves: a column narrower than its longest word, in a cell the save wrote,
// narrowed or gave another size, and in any cell where the measures leave no doubt (broken-words.ts). One ⚑ names each such column with its word and the width that word needs, and what to
// write on the table's line for every word to stay whole: the columns' widths, taken from what the other columns can
// spare, then from the room beside the table; else a smaller text size; else no figure, and fewer columns or shorter
// words. A cell across several columns is left to the ⚑ of a cell that takes more lines (lone-words.ts).
import { LEAST_PT } from "@agentic-office/contracts";
import { widthsFact } from "@agentic-office/service/ao/deck";
import { brokenWord, packMetrics, type BodyFit } from "@agentic-office/service/core/fit";
import { columnWidths, plainText, smallerInTable, type Measured } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { surelyBroken, type LaidAt } from "./broken-words.ts";
import { roomRight } from "./one-line.ts";
import { sizeText } from "./text-size.ts";

const IN = 914_400;
/** What a word keeps free in its column at least, for a drawing whose letters come a little wider. */
const SPARE = IN / 25;
/** Widths a ⚑ names are rounded up to a twentieth of an inch. */
const STEP = IN / 20;
const HUNDREDTH = IN / 100;

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);
const roomFor = (word: number): number => Math.ceil((word + SPARE) / STEP) * STEP;

/** `xs` with the largest lowered alike, none under its floor, until they add up to `to`, or as near as the floors let. */
function lowered(xs: readonly number[], floors: readonly number[], to: number): readonly number[] {
  if (sum(xs) <= to) return xs;
  const under = (cap: number): number[] =>
    xs.map((x, k) => Math.max(Math.min(x, cap), Math.min(x, floors[k] ?? 0)));
  let [lo, hi] = [0, Math.max(...xs)];
  while (hi - lo > 1) {
    const cap = (lo + hi) / 2;
    if (sum(under(cap)) > to) hi = cap;
    else lo = cap;
  }
  return under(lo);
}

/** Widths as a line writes them, in inches to the hundredth, that add up to `total` EMU, the widest taking the rest. */
function written(xs: readonly number[], total: number): number[] {
  const out = xs.map((x) => Math.floor(x / HUNDREDTH + 0.01));
  const widest = out.indexOf(Math.max(...out));
  return out.map((x, k) => (k === widest ? x + Math.floor(total / HUNDREDTH + 0.01) - sum(out) : x) / 100);
}

/**
 * The columns' widths in inches, `now` with each too narrow for its longest word widened to it, in `total` EMU: the
 * others give what they have beside their words on one line first, and wrap more only then. Null where the longest words
 * do not stand side by side in `total`.
 */
function whole(now: readonly number[], m: Measured, total: number): number[] | null {
  const need = m.least.map(roomFor);
  if (sum(need) > total) return null;
  const want = now.map((w, k) => Math.max(w, need[k] ?? 0));
  const oneLine = m.natural.map((x, k) => Math.max(x + SPARE, need[k] ?? 0));
  const to = Math.min(sum(want), total);
  return written(lowered(lowered(want, oneLine, to), need, to), to);
}

type TableAt = LaidAt;

/** What to write on the table's line for its longest words to stand whole. */
function answer(at: TableAt, p: PieceModel, m: Measured): string {
  const now = p.table?.cols ?? [];
  const total = sum(now);
  const room = roomRight(p, at.path, at.slide.pieces, at.deck.size.cx) ?? 0;
  const widths = whole(now, m, total) ?? whole(now, m, total + Math.max(0, room));
  if (widths !== null) return `\`${widthsFact(widths)}\` on the table's line keeps every word whole`;
  for (const { pt, upTo, of } of p.table === null ? [] : smallerInTable(at, p.table)) {
    const fit = whole(now, columnWidths(at, packMetrics(), of), total);
    if (fit === null) continue;
    const same = fit.every((w, k) => Math.abs(w * IN - (now[k] ?? 0)) < HUNDREDTH);
    const size = `\`${sizeText(pt, upTo ?? pt)}\``;
    return same
      ? `${size} on the table's line keeps every word whole`
      : `${size} and \`${widthsFact(fit)}\` on the table's line keep every word whole`;
  }
  return `no text size of ${LEAST_PT} pt or more keeps every word whole in ${(total / IN).toFixed(2)} in: a wider table does, or its columns on two slides`;
}

/**
 * The first word a cell of one column breaks inside itself, `wrote` or not: then only one it surely breaks. Null for a
 * cell that breaks none, or spans columns.
 */
function wordIn(at: TableAt, p: PieceModel, b: BodyFit, wrote: boolean): string | null {
  const cell = p.table?.rows[b.cell?.[0] ?? -1]?.cells[b.cell?.[1] ?? -1];
  if (cell === undefined || cell.gridSpan > 1 || cell.hMerge || cell.vMerge) return null;
  if (!wrote) return surelyBroken(at, cell.text, b).values().next().value ?? null;
  for (const [i, para] of cell.text.paragraphs.entries()) {
    const word = brokenWord(plainText(para), b.layout.counts[i] ?? []);
    if (word !== null) return word;
  }
  return null;
}

export interface BrokenCells {
  readonly flags: readonly string[];
  /** The cells the flags are of, "row,column" from 0. */
  readonly cells: ReadonlySet<string>;
}

/**
 * The ⚑ of a table whose columns break a word, in a cell the save `wrote`, by row and column, or surely; `fits` are its
 * cells'.
 * `asked`: the ⚑ of its foot names other widths, which hold its longest words (core/pieces/past-place.ts).
 */
export function brokenCells(
  at: TableAt,
  p: PieceModel,
  fits: readonly BodyFit[],
  wrote: (r: number, k: number) => boolean,
  asked: boolean,
): BrokenCells {
  const cells = new Set<string>();
  const words = new Map<number, string>();
  for (const b of fits) {
    const word = b.cell === undefined ? null : wordIn(at, p, b, wrote(...b.cell));
    if (b.cell === undefined || word === null) continue;
    cells.add(b.cell.join());
    const [, k] = b.cell;
    if (word.length > (words.get(k) ?? "").length) words.set(k, word);
  }
  if (words.size === 0) return { flags: [], cells };
  const m = columnWidths(at, packMetrics());
  const said = [...words]
    .sort(([a], [b]) => a - b)
    .map(([k, word], i) => {
      const width = `${(roomFor(m.least[k] ?? 0) / IN).toFixed(2)} in`;
      return i === 0
        ? `column ${k + 1} breaks "${word}" inside the word, which needs a column ${width} wide`
        : `column ${k + 1} "${word}", which needs ${width}`;
    });
  return { flags: [`⚑ ${said.join(", ")}: ${asked ? "the widths the ⚑ of its foot names keep every word whole" : answer(at, p, m)}`], cells };
}
