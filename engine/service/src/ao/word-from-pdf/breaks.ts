// Where a PDF's lines part, read from where they stand: a line that ends short of its column though the next line's
// first word would have fit was ended by hand (an address, a signature), so the next line starts a paragraph; a gap
// within a table's line wider than a word space parts two cells; and a unit that starts above the last one's end,
// to its right, or on a later page, is where the reading turned to a new column or page.
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import type { Unit } from "./read.ts";

const sizeOf = (l: TextLine): number => l.spans[0]?.size ?? 10;

/** The right edge of the column a line starts in: the farthest any line starting there reaches on its page. */
export function columnEdge(page: PageModel, line: TextLine): number {
  const near = page.lines.filter((l) => Math.abs(l.rect.x0 - line.rect.x0) <= 6);
  return Math.max(line.rect.x1, ...near.map((l) => l.rect.x1));
}

/** Whether `line` ends with room left for `next`'s first word and a space: a break typed, not a wrap. */
function endedShort(line: TextLine, next: TextLine, edge: number): boolean {
  if (Math.abs(line.rect.x0 - next.rect.x0) > 2) return false;
  const text = next.text.trim();
  const word = text.split(/\s/u)[0] ?? "";
  const each = (next.rect.x1 - next.rect.x0) / Math.max(1, text.length);
  return line.rect.x1 + 0.3 * sizeOf(line) + word.length * each < edge - 0.5 * sizeOf(line);
}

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

/** A table line's cells: its words parted where a space between them is wider than most of a letter's height. */
export function cellsOf(line: TextLine): string[] {
  const cells: string[] = [""];
  let right: number | null = null;
  for (const span of line.spans) {
    const wide = 0.8 * span.size;
    if (right !== null && span.rect.x0 - right > wide) cells.push("");
    for (let i = 0; i < span.text.length; i++) {
      const ch = span.text[i] ?? "";
      const gap = (span.xs[2 * i + 1] ?? 0) - (span.xs[2 * i] ?? 0);
      if (/\s/u.test(ch) && gap > wide) cells.push("");
      else cells[cells.length - 1] += ch;
    }
    right = span.rect.x1;
  }
  return cells.map((c) => c.trim()).filter((c) => c !== "");
}

/** Whether `b` starts where the reading turned from `a`: a later page, or above `a`'s end and to its right. */
export function turned(a: Unit, b: Unit): boolean {
  const end = a.lines.at(-1);
  const start = b.lines[0];
  if (end === undefined || start === undefined) return false;
  if (b.page !== a.page) return b.page === a.page + 1;
  return start.rect.top < end.rect.top && start.rect.x0 > end.rect.x0 + 3 * sizeOf(end);
}
