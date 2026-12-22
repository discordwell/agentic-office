// Where a PDF's lines part, read from where they stand: a line that ends short of its column though the next line's
// first word would have fit was ended by hand (an address, a signature), so the next line starts a paragraph; a gap
// within a table's line wider than a word space parts two cells; and a unit that starts above the last one's end,
// to its right, or on a later page, is where the reading turned to a new column or page.
import type { TextLine } from "../../core/pdf/read/index.ts";
import type { Unit } from "./read.ts";
import { seamOf } from "./seams.ts";
import type { TabAt } from "./types.ts";

const sizeOf = (l: TextLine): number => l.spans[0]?.size ?? 10;

/** An address, a sign-off or a verse is no longer than this, in lines (inferred). */
const FEW = 8;

/**
 * Whether lines are few, each under the one before and started as a name or a figure is, and none as long as half
 * their column, which ends at `right`: ended by hand, not wrapped, though no other line starts where they do and shows
 * how far one goes.
 */
const short = (lines: readonly TextLine[], right: number): boolean =>
  lines.length <= FEW &&
  lines.every(
    (l, k) =>
      l.base - (lines[k - 1]?.base ?? -Infinity) > 0.5 * sizeOf(l) &&
      /^[^\p{L}]*(?:\p{Lu}|\d)/u.test(l.text.trim()) &&
      l.rect.x1 - l.rect.x0 < (right - l.rect.x0) / 2,
  );

/**
 * The right edge of the text `line` starts in: the farthest any line starting there reaches, `among` those over and
 * under it; the farthest any of them reaches where the lines it stands with, `own`, are short.
 */
export function columnEdge(among: readonly TextLine[], line: TextLine, own: readonly TextLine[]): number {
  const right = Math.max(line.rect.x1, ...among.map((l) => l.rect.x1));
  if (short(own, right)) return right;
  return Math.max(line.rect.x1, ...among.filter((l) => Math.abs(l.rect.x0 - line.rect.x0) <= 6).map((l) => l.rect.x1));
}

/** Whether `line` ends with room left for `next`'s first word and a space. */
export function roomFor(line: TextLine, next: TextLine, edge: number): boolean {
  const text = next.text.trim();
  const word = text.split(/\s/u)[0] ?? "";
  const each = (next.rect.x1 - next.rect.x0) / Math.max(1, text.length);
  return line.rect.x1 + 0.3 * sizeOf(line) + word.length * each < edge - 0.5 * sizeOf(line);
}

/** Whether a line under another at its left was started by hand: the one above, no word parted at its end, had room for its first word. */
const endedShort = (line: TextLine, next: TextLine, edge: number): boolean =>
  seamOf(line.text.trimEnd(), next.text.trimStart()) !== "open" &&
  Math.abs(line.rect.x0 - next.rect.x0) <= 2 && roomFor(line, next, edge);

/** The baseline step most of the lines take one to the next; null for one line. */
function usualStep(lines: readonly TextLine[]): number | null {
  const steps = lines.slice(1).map((l, k) => l.base - (lines[k]?.base ?? l.base)).sort((a, b) => a - b);
  return steps[Math.floor(steps.length / 2)] ?? null;
}

/**
 * A text unit's lines as paragraphs, cut after each line ended short of `edge`; `tight` where the next paragraph
 * follows at the usual line step, with no space between, as an address's lines do.
 */
export function linesApart(lines: readonly TextLine[], edge: number): { lines: TextLine[]; tight: boolean }[] {
  const out: { lines: TextLine[]; tight: boolean }[] = [];
  const step = usualStep(lines);
  let cur: TextLine[] = [];
  lines.forEach((line, k) => {
    cur.push(line);
    const next = lines[k + 1];
    if (next === undefined || !endedShort(line, next, edge)) return;
    const tight = step !== null && next.base - line.base <= step + 0.2 * sizeOf(line);
    out.push({ lines: cur, tight });
    cur = [];
  });
  if (cur.length > 0) out.push({ lines: cur, tight: false });
  return out;
}

export interface Cell {
  readonly text: string;
  readonly x0: number;
  readonly x1: number;
}

/** A table line's cells: its words parted where a space between them is wider than most of a letter's height. */
export function cellsOf(line: TextLine): Cell[] {
  const cells: { text: string; x0: number; x1: number }[] = [];
  let open = false;
  let right: number | null = null;
  const put = (ch: string, x0: number, x1: number): void => {
    const cell = cells.at(-1);
    if (cell === undefined || !open) cells.push({ text: ch, x0, x1 });
    else cells[cells.length - 1] = { ...cell, text: cell.text + ch, x1 };
    open = true;
  };
  let i = 0;
  for (const span of line.spans) {
    const wide = 0.8 * span.size;
    if (right !== null && span.rect.x0 - right > wide) open = false;
    for (let k = 0; k < span.text.length; k++) {
      const ch = span.text[k] ?? "";
      const [x0 = 0, x1 = 0] = [span.xs[2 * k], span.xs[2 * k + 1]];
      // A space the line's text has between two words and no span draws.
      while (i < line.text.length && line.text[i] !== ch && /\s/u.test(line.text[i] ?? "")) {
        if (open) put(" ", right ?? x0, x0);
        i++;
      }
      if (line.text[i] === ch) i++;
      if (/\s/u.test(ch) && x1 - x0 > wide) open = false;
      else if (open || !/\s/u.test(ch)) put(ch, x0, x1);
      right = x1;
    }
    right = span.rect.x1;
  }
  return cells.map((c) => ({ ...c, text: c.text.trim() })).filter((c) => c.text !== "");
}

/** A column of a table's rows: how far its cells reach, and the tab stop that sets them where they stand. */
interface Stand {
  readonly x0: number;
  readonly x1: number;
  readonly stop: TabAt;
}

/** The columns of the rows whose cells number as most rows' do, two or more; the more cells of a tie. */
function standsOf(rows: readonly (readonly Cell[])[]): Stand[] {
  const counts = new Map<number, number>();
  for (const r of rows) if (r.length > 1) counts.set(r.length, (counts.get(r.length) ?? 0) + 1);
  const n = [...counts].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0]?.[0] ?? 0;
  const spread = (xs: number[]): number => Math.max(...xs) - Math.min(...xs);
  return Array.from({ length: n }, (_, j) => {
    const col = rows.flatMap((r) => (r.length === n ? (r[j] ?? []) : []));
    const [lefts, rights] = [col.map((c) => c.x0), col.map((c) => c.x1)];
    const [x0, x1] = [Math.min(...lefts), Math.max(...rights)];
    return { x0, x1, stop: spread(rights) < spread(lefts) ? { at: x1, right: true } : { at: x0, right: false } };
  });
}

/**
 * A table's rows of cells as lines of words apart by tabs, and the tab stops that set them: one for each column after
 * the first, at its cells' left where they stand left, at their right where their right ends line up more closely. A
 * row of fewer cells has an empty one for each column it passes over, so its words stand in their own.
 */
export function tabbed(rows: readonly (readonly Cell[])[]): { rows: string[][]; stops: TabAt[] } {
  const stands = standsOf(rows);
  const place = (r: readonly Cell[]): string[] => {
    if (r.length >= stands.length) return r.map((c) => c.text);
    const out: string[] = [];
    for (const c of r) {
      const at = stands.findIndex((s, j) => j >= out.length && c.x0 < s.x1 && c.x1 > s.x0);
      while (out.length < at) out.push("");
      out.push(c.text);
    }
    return out;
  };
  return { rows: rows.map(place), stops: stands.slice(1).map((s) => s.stop) };
}

/** Whether a unit's last line had room for the first word of the unit after it: it was not cut there. */
export function endsBefore(a: Unit, b: Unit): boolean {
  const [end, next] = [a.lines.at(-1), b.lines[0]];
  return end !== undefined && next !== undefined && roomFor(end, next, columnEdge(a.among, end, [...a.lines, next]));
}

/** Whether `b` starts where the reading turned from `a`: a later page, the next column, or above `a`'s end and to its right. */
export function turned(a: Unit, b: Unit): boolean {
  const end = a.lines.at(-1);
  const start = b.lines[0];
  if (end === undefined || start === undefined) return false;
  if (b.page !== a.page) return b.page === a.page + 1;
  if (a.lane !== null && b.lane !== null) return a.lane.of === b.lane.of && b.lane.index === a.lane.index + 1;
  return start.rect.top < end.rect.top && start.rect.x0 > end.rect.x0 + 3 * sizeOf(end);
}
