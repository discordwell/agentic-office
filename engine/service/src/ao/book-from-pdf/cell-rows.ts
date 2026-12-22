// The rows of a table no rules part, where cells wrap in more than one of its columns: in each column by itself the
// lines of one cell stand a line's pitch apart and those of two cells further, so the lines part into cells; cells
// beside one another, set at the top, the middle or the foot of their row, are one row.
import { FIGURE, type Row, type Word } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { wordsText } from "./kinds.ts";

/** A cell's lines stand no further apart than this many times their size. */
const PITCH = 1.8;
/** How far the pitches of a cell's lines differ as a browser rounds them to its dots, and how much further two cells stand apart, in points. */
const SAME = 0.8;
const APART = 1.2;
/** A word space's share of its words' size. */
const SPACE = 0.28;

/** One column's words on one baseline. */
interface Line {
  readonly base: number;
  readonly size: number;
  readonly words: readonly Word[];
}

const width = (ws: readonly Word[]): number => (ws.at(-1)?.x1 ?? 0) - (ws[0]?.x0 ?? 0);

/** How far the lines within a cell stand apart at most, in points, and whether steps between two cells show it. */
interface Within {
  readonly most: number;
  readonly shown: boolean;
}

/** Midway between the pitch of a cell's lines and the least step between two cells, where the steps are of two kinds; else the one pitch there is; null where that is none of a cell's lines. */
function within(columns: readonly (readonly Line[])[]): Within | null {
  const steps = columns.flatMap((ls) => ls.slice(1).map((l, k) => ({ by: l.base - (ls[k]?.base ?? 0), size: l.size }))).sort((a, b) => a.by - b.by);
  const end = steps.findIndex((s, k) => k > 0 && s.by - (steps[k - 1]?.by ?? 0) > SAME);
  const [last, next] = [steps.at(end < 0 ? -1 : end - 1), steps[end]];
  if (last === undefined || last.by > PITCH * last.size) return null;
  if (next === undefined) return { most: last.by, shown: false };
  return next.by - last.by < APART ? null : { most: (last.by + next.by) / 2, shown: true };
}

/** Whether a line goes on from the one over it in its cell: false for a figure under a figure or a word there was room for over it; null where the line over it is one word, which says nothing. */
function goesOn(above: Line, next: Line, widest: number): boolean | null {
  if (FIGURE.test(wordsText(above.words)) && FIGURE.test(wordsText(next.words))) return false;
  if (above.words.length < 2) return null;
  return width(above.words) + SPACE * next.size + width(next.words.slice(0, 1)) > widest - 0.5 * next.size;
}

/** A column's lines as cells, none of whose lines stand further apart than `most`. */
function cellsOf(lines: readonly Line[], most: number): Line[][] {
  const out: Line[][] = [];
  for (const l of lines) {
    const last = out.at(-1)?.at(-1);
    if (last === undefined || l.base - last.base > most) out.push([l]);
    else out.at(-1)?.push(l);
  }
  return out;
}

/** What the lines set close under others in one column say of whether they are one cell's. */
const said = (cells: readonly (readonly Line[])[]): boolean[] => {
  const widest = Math.max(...cells.flat().map((l) => width(l.words)));
  return cells.flatMap((c) => c.slice(1).flatMap((l, k) => goesOn(c[k] as Line, l, widest) ?? []));
};

/** The lines as rows, each its lines; null where nothing shows which lines are one cell's. */
export function cellRows(rows: readonly Row[], spans: readonly Span[], at: ReadonlyMap<Word, number>): Row[][] | null {
  const columns = spans.map((_, j) =>
    rows.flatMap((r): Line[] => {
      const words = r.words.filter((w) => at.get(w) === j);
      return words.length === 0 ? [] : [{ base: r.base, size: r.size, words }];
    }),
  );
  const pitch = within(columns);
  if (pitch === null) return null;
  const cells = columns.map((ls) => cellsOf(ls, pitch.most));
  const signs = cells.flatMap(said);
  if (signs.length === 0 || signs.filter((s) => s).length < (pitch.shown ? 0.75 : 1) * signs.length) return null;
  // Lines all of one pitch are one row's where no two of them hold a word in each column.
  const held = (r: Row): number => new Set(r.words.map((w) => at.get(w))).size;
  const full = Math.max(...rows.map(held));
  if (!pitch.shown && rows.filter((r) => held(r) === full).length > 1) return null;
  const down = cells
    .flat()
    .map((c) => [(c[0]?.base ?? 0) - 0.7 * (c[0]?.size ?? 0), (c.at(-1)?.base ?? 0) + 0.2 * (c.at(-1)?.size ?? 0)] as const)
    .sort((a, b) => a[0] - b[0]);
  const feet: number[] = [];
  for (const [top, foot] of down) {
    const last = feet.at(-1);
    if (last !== undefined && top < last) feet[feet.length - 1] = Math.max(last, foot);
    else feet.push(foot);
  }
  const out: Row[][] = feet.map(() => []);
  for (const r of rows) out[feet.findIndex((f) => r.base < f)]?.push(r);
  return out.filter((g) => g.length > 0);
}
