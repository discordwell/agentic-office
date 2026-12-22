// The heading rows of a table no rule parts into cells: which column, or run of columns, each run of its words heads.
// A heading over several columns shows by a rule drawn under it across them, by standing midway over them, or by the
// columns under it with a heading of their own and none above. Where only the last says so, its place is not sure.
import type { Drawn } from "../../core/pdf/read/index.ts";
import type { Row, Word } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { beside } from "./gutters.ts";

export interface HeadCell {
  readonly row: number;
  readonly rows: number;
  readonly col: number;
  readonly cols: number;
  readonly words: readonly Word[];
  readonly unsure: boolean;
}

/** Words further apart than this share of their size are two headings (inferred, as cells' are). */
const APART = 0.8;

interface Chunk extends Span {
  readonly words: readonly Word[];
}

interface Placed extends Chunk {
  readonly line: number;
  from: number;
  to: number;
  unsure: boolean;
}

const mid = (s: Span): number => (s.x0 + s.x1) / 2;
const over = (a: Span, b: Span): number => Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);

/** A line's words as headings: words a word space apart are one, but where each stands in a column of its own. */
function chunksOf(row: Row, columns: readonly Span[]): Chunk[] {
  const own = (w: Word): number => {
    const its = columns.flatMap((c, j) => (over(c, w) > 0 ? [j] : []));
    return its.length === 1 ? (its[0] ?? -1) : -1;
  };
  const out: Chunk[] = [];
  for (const w of row.words) {
    const last = out.at(-1);
    const prior = last?.words.at(-1);
    const near = prior !== undefined && w.x0 - prior.x1 <= APART * w.size;
    const other = prior !== undefined && own(w) >= 0 && own(prior) !== own(w);
    const starts = Math.abs(w.x0 - (columns[own(w)]?.x0 ?? Infinity)) <= 1.5;
    const parted = other && w.x0 - prior.x1 > (own(prior) >= 0 ? 0.35 : starts ? 0.12 : Infinity) * w.size;
    if (last !== undefined && near && !parted) out[out.length - 1] = { words: [...last.words, w], x0: last.x0, x1: w.x1 };
    else out.push({ words: [w], x0: w.x0, x1: w.x1 });
  }
  return out;
}

const textOf = (c: Chunk): string => c.words.map((w) => w.line.text.slice(w.from, w.to)).join(" ");

const nearest = (c: Span, columns: readonly Span[]): number => {
  const far = columns.map((s) => Math.max(s.x0 - c.x1, c.x0 - s.x1));
  return far.indexOf(Math.min(...far));
};

/** The columns a rule under a heading, and under no other on its line, runs across, short of the whole table; null for none. */
function ruledUnder(c: Chunk, line: readonly Chunk[], base: number, next: number, columns: readonly Span[], strokes: readonly Drawn[]): readonly [number, number] | null {
  const rules = strokes.filter((s) => s.bottom - s.top <= 3 && s.top > base - 1 && s.bottom < next + 1 && s.x0 <= c.x0 + 2 && s.x1 >= c.x1 - 2);
  for (const r of rules) {
    if (line.some((o) => o !== c && mid(o) > r.x0 && mid(o) < r.x1)) continue;
    const under = columns.flatMap((s, j) => (mid(s) > r.x0 && mid(s) < r.x1 ? [j] : []));
    if (under.length > 1 && under.length < columns.length) return [under[0] ?? 0, under.at(-1) ?? 0];
  }
  return null;
}

/**
 * The heading rows' cells over a table's columns. `strokes`: the page's drawn lines, a rule under a heading of several
 * columns among them.
 */
export function headCells(rows: readonly Row[], columns: readonly Span[], strokes: readonly Drawn[]): { readonly rows: number; readonly cells: HeadCell[] } {
  const placed: Placed[][] = rows.map((r, line) => {
    const chunks = chunksOf(r, columns);
    return chunks.map((c): Placed => {
      const its = columns.flatMap((s, j) => (over(s, c) > 0 ? [j] : []));
      const [from, to] = [its[0] ?? nearest(c, columns), its.at(-1) ?? nearest(c, columns)];
      const ruled = ruledUnder(c, chunks, r.base, rows[line + 1]?.top ?? r.bottom + 6, columns, strokes);
      return { ...c, line, from: ruled?.[0] ?? from, to: ruled?.[1] ?? to, unsure: false };
    });
  });
  /** The headings on the lines under a line; one beside it, at the middle of two rows, is under neither. */
  const below = (line: number): Placed[] => placed.flatMap((l, k) => (k > line && !beside(rows[line]?.base ?? 0, rows[k] as Row) ? l.filter((c) => !midway(line, k, c)) : []));
  const midway = (line: number, k: number, c: Placed): boolean => {
    const at = (j: number): number => rows[j]?.base ?? 0;
    const shares = (j: number): boolean => placed[j]?.some((o) => o.from <= c.to && o.to >= c.from) === true;
    return placed.some((_, m) => m > k && Math.abs(at(k) - (at(line) + at(m)) / 2) <= 0.2 * (rows[k]?.size ?? 10) && !shares(line) && !shares(m));
  };
  const under = (line: number, j: number): boolean => below(line).some((c) => c.from <= j && c.to >= j);
  placed.forEach((line, k) => {
    const its = below(k);
    const own = line.filter((c) => under(k, c.from));
    if (own.length === 0) return;
    const covers = (c: Placed, j: number): boolean => c.from <= j && c.to >= j;
    // The columns of two headings on a line above are not one's here.
    const apart = (a: number, b: number): boolean => placed.slice(0, k).some((l) => l.some((c) => covers(c, a) !== covers(c, b)));
    const free = (j: number): boolean => columns[j] !== undefined && under(k, j) && !line.some((c) => covers(c, j));
    // A column is as wide as its words and the headings under this line.
    const reach = (j: number): Span => {
      const all = [columns[j] ?? { x0: 0, x1: 0 }, ...its.filter((c) => c.from === j && c.to === j)];
      return { x0: Math.min(...all.map((s) => s.x0)), x1: Math.max(...all.map((s) => s.x1)) };
    };
    const [here, next] = [rows[k], rows.find((r, j) => j > k && !beside(rows[k]?.base ?? 0, r))];
    // Lines as close as a heading's own that wraps are one heading, but where the headings under them come again.
    const words = its.map(textOf);
    const wraps = here !== undefined && next !== undefined && next.base - here.base <= 1.3 * here.size && new Set(words).size === words.length;
    const offMiddle = (c: Placed, a: number, z: number): number => Math.abs(mid({ x0: reach(a).x0, x1: reach(z).x1 }) - mid(c));
    const widest = (c: Placed): { from: number; to: number; off: number } => {
      let best = { from: c.from, to: c.to, off: offMiddle(c, c.from, c.to) };
      for (let a = c.from; a === c.from || (free(a) && !apart(a, c.from)); a--)
        for (let z = c.to; z === c.to || (free(z) && !apart(z, c.from)); z++) if (offMiddle(c, a, z) < best.off - 1) best = { from: a, to: z, off: offMiddle(c, a, z) };
      return best;
    };
    const middles = own.map(widest);
    // Headings that start where their first columns do stand at the left of theirs, whatever their middles are near.
    const left = own.every((c) => Math.abs(c.x0 - reach(c.from).x0) <= 2) && middles.some((m) => m.off > 1.5);
    if (!left)
      own.forEach((c, i) => {
        const m = middles[i] ?? c;
        if (!(wraps && m.to - m.from < 2 && c.from === c.to)) [c.from, c.to] = [m.from, m.to];
      });
    if (wraps) return;
    // Columns left with a heading of their own and none above are the heading's to their left.
    for (const c of own)
      while (free(c.to + 1) && !apart(c.to + 1, c.from)) {
        c.to++;
        c.unsure = true;
      }
    // Where every other's columns start with the same heading, so do the first's.
    const starts = own.map((c) => its.filter((i) => i.from === c.from).map(textOf).join(" "));
    const [first, start] = [own[0], starts[1]];
    const before = its.filter((i) => first !== undefined && i.from === first.from - 1).map(textOf).join(" ");
    if (first !== undefined && own.length > 2 && start !== "" && starts.slice(1).every((s) => s === start) && before === start && free(first.from - 1)) {
      first.from--;
      first.unsure = false;
    }
    // The same headings under each say where each ends.
    const same = own.map((c) => its.filter((i) => i.from >= c.from && i.to <= c.to).map(textOf).join("|"));
    if (own.length > 1 && same.every((u) => u === same[0])) for (const c of own) c.unsure = false;
  });
  const groups = placed.flat().filter((c) => c.to > c.from && under(c.line, c.from));
  const levels = [...new Set(groups.map((g) => g.line))].sort((a, b) => a - b);
  const height = levels.length + 1;
  const cells: HeadCell[] = groups.map((g) => ({ row: levels.indexOf(g.line), rows: 1, col: g.from, cols: g.to - g.from + 1, words: g.words, unsure: g.unsure }));
  columns.forEach((_, j) => {
    const words = placed.flat().filter((c) => !groups.includes(c) && c.from <= j && j <= c.to);
    const mine = words.filter((c) => c.from === j).flatMap((c) => c.words);
    if (mine.length === 0) return;
    const above = groups.filter((g) => g.from <= j && g.to >= j);
    const row = Math.max(0, ...above.map((g) => levels.indexOf(g.line) + 1));
    cells.push({ row, rows: height - row, col: j, cols: 1, words: mine, unsure: words.some((c) => c.to > c.from) });
  });
  return { rows: height, cells };
}
