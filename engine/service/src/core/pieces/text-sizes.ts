// The sizes a piece's words are drawn at, their own and the ones they take from their place, and what each becomes when
// a save gives the piece a new size: words of one size take it, and words of several keep the larger ones larger, so a
// heading stays one over the lines under it.
import { LEAST_PT } from "@agentic-office/contracts";
import {
  effectiveRun,
  type DeckModel,
  type PieceModel,
  type SlideModel,
  type TableCell,
  type TextAt,
} from "../pml/index.ts";

type Body = NonNullable<PieceModel["text"]>;

/** A run of a body with words: the size it is drawn at and how many letters it has. */
export interface SizedRun {
  readonly pt: number;
  readonly letters: number;
  /** The run states the size itself, where another takes it from its paragraph's place. */
  readonly own: boolean;
}

/** Every run with words of a body's paragraph `i`, in order. */
export function sizedRunsAt(deck: DeckModel, slide: SlideModel, at: TextAt, body: Body, i: number): SizedRun[] {
  return (body.paragraphs[i]?.runs ?? []).flatMap((r, j) => {
    const letters = "text" in r ? r.text.trim().length : 0;
    if (letters === 0 || !("props" in r)) return [];
    return [{ pt: effectiveRun(deck, slide, at, i, j).sizePt, letters, own: r.props.size !== undefined }];
  });
}

/** Every run with words of a body, in order. */
export const sizedRuns = (deck: DeckModel, slide: SlideModel, at: TextAt, body: Body): SizedRun[] =>
  body.paragraphs.flatMap((_, i) => sizedRunsAt(deck, slide, at, body, i));

/**
 * What a new size is to words of several: with `upTo` "in proportion", the size most of them have becomes `pt` and the
 * others keep their proportion to it; with a number, the smallest becomes `pt`, the largest `upTo`, the others between.
 */
export interface AskedSize {
  readonly pt: number;
  readonly upTo: "in proportion" | number;
}

/** The size most of the words have, by their letters; the smaller of two that share them. */
function mostOf(runs: readonly SizedRun[]): number {
  const letters = new Map<number, number>();
  for (const r of runs) letters.set(r.pt, (letters.get(r.pt) ?? 0) + r.letters);
  return [...letters].sort((a, b) => b[1] - a[1] || a[0] - b[0])[0]?.[0] ?? 0;
}

/** The new size of words drawn at a size, in points; null for words of fewer than two, which have none to keep apart. */
export function sizesTogether(
  runs: readonly SizedRun[],
  asked: AskedSize,
): ((pt: number) => number) | null {
  const sizes = runs.map((r) => r.pt);
  const [least, largest] = [Math.min(...sizes), Math.max(...sizes)];
  if (sizes.length === 0 || least === largest) return null;
  const { pt, upTo } = asked;
  if (upTo !== "in proportion") {
    const step = (upTo - pt) / (largest - least);
    return (s) => (s <= least ? pt : s >= largest ? upTo : Math.round(pt + (s - least) * step));
  }
  const most = mostOf(runs);
  return (drawn) => {
    // A blank run or an end mark drawn past the words' own sizes takes the nearest of theirs.
    const s = Math.min(Math.max(drawn, least), largest);
    const now = Math.round((s * pt) / most);
    if (s === most) return pt;
    // Whole points round two near sizes to one, and a smaller size is not taken under the least a reader reads.
    return s > most ? Math.max(now, Math.floor(pt) + 1) : Math.min(pt, Math.max(now, Math.min(s, LEAST_PT)));
  };
}

/** The sizes words can take that are smaller than they are drawn at. */
export interface SmallerSize {
  readonly pt: number;
  /** The largest of several, whose smallest is `pt`. */
  readonly upTo?: number;
  /** What a word drawn at a size takes. */
  readonly of: (pt: number) => number;
}

/**
 * The sizes words can take under `own`, the largest they are drawn at, down to the least a flag names, the largest
 * first, as `text N pt` or `text N–M pt` writes them: words of several sizes stay apart.
 */
export function smallerSizes(runs: readonly SizedRun[], own: number): SmallerSize[] {
  const words = runs.map((r) => r.pt);
  const [least, largest] = [Math.min(...words), Math.max(...words)];
  const down = Array.from({ length: Math.max(0, Math.ceil(own) - LEAST_PT) }, (_, k) => Math.ceil(own) - 1 - k);
  return down.flatMap((n): SmallerSize[] => {
    const to = sizesTogether(runs, { pt: n, upTo: "in proportion" });
    if (to === null) return [{ pt: n, of: () => n }];
    const [pt, upTo] = [to(least), to(largest)];
    // The range a line takes draws the sizes between as it writes them.
    const of = pt < upTo && upTo < largest ? sizesTogether(runs, { pt, upTo }) : null;
    return of === null ? [] : [{ pt, upTo, of }];
  });
}

/** The largest size a table cell's text is drawn at, its end marks' where it has no words; null where none reads. */
export function cellSize(
  d: { readonly deck: DeckModel; readonly slide: SlideModel; readonly path: readonly number[] },
  r: number,
  c: number,
  cell: TableCell,
): number | null {
  const at = { piece: d.path, cell: [r, c] as const };
  const sizes = cell.text.paragraphs.flatMap((para, i) =>
    Array.from({ length: para.runs.length + 1 }, (_, j) => effectiveRun(d.deck, d.slide, at, i, j).sizePt),
  );
  return sizes.length === 0 ? null : Math.max(...sizes);
}

/** The sizes a table's cells can take that are smaller than they are drawn at. */
export function smallerInTable(
  d: { readonly deck: DeckModel; readonly slide: SlideModel; readonly path: readonly number[] },
  table: NonNullable<PieceModel["table"]>,
): SmallerSize[] {
  const cells = table.rows.flatMap((row, r) => row.cells.map((cell, c) => [r, c, cell] as const));
  const runs = cells.flatMap(([r, c, cell]) =>
    cell.hMerge || cell.vMerge ? [] : sizedRuns(d.deck, d.slide, { piece: d.path, cell: [r, c] }, cell.text),
  );
  const own = cells.flatMap(([r, c, cell]) => cellSize(d, r, c, cell) ?? []);
  return smallerSizes(runs, Math.max(0, ...own));
}
