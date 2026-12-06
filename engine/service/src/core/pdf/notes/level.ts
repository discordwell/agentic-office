// The page's rows a printed note's box sits beside: the row level with its first line of text, and the other rows its
// height reaches beside. A margin box four lines tall beside a table's row reads as about the rows under it too, so
// the receipt names them.
import type { Rect } from "@agentic-office/types";
import type { PageModel } from "../read/index.ts";
import { FIRST_LINE, FOOT } from "./place.ts";

/** Lines whose middles are this close, in points, are one row. */
const ROW = 2;
/** The most of a row's words a receipt quotes. */
const QUOTED = 48;

export interface Row {
  readonly top: number;
  readonly bottom: number;
  readonly mid: number;
  /** Its lines' words, left to right. */
  readonly text: string;
}

/** The page's seen lines as rows, top to bottom. */
export function rowsOf(page: PageModel): Row[] {
  const lines = page.lines
    .filter((l) => !l.invisible && l.text.trim() !== "")
    .map((l) => ({ r: l.rect, mid: (l.rect.top + l.rect.bottom) / 2, text: l.text.trim() }))
    .sort((a, b) => a.mid - b.mid);
  const groups: (typeof lines)[] = [];
  for (const l of lines) {
    const last = groups.at(-1);
    const first = last?.[0];
    if (last !== undefined && first !== undefined && l.mid - first.mid <= ROW) last.push(l);
    else groups.push([l]);
  }
  return groups.map((g) => ({
    top: Math.min(...g.map((l) => l.r.top)),
    bottom: Math.max(...g.map((l) => l.r.bottom)),
    mid: g.reduce((s, l) => s + l.mid, 0) / g.length,
    text: [...g]
      .sort((a, b) => a.r.x0 - b.r.x0)
      .map((l) => l.text)
      .join(" "),
  }));
}

/** The middle of a printed box's first line of text, where place.ts sets it level: a tall box's first line, else its middle. */
const firstLine = (box: Rect): number =>
  box.bottom - box.top > FOOT ? box.top + FIRST_LINE : (box.top + box.bottom) / 2;

/** How far, in points, a box may reach over a row's glyphs and still sit beside the rows around it alone. */
const OVER = 1;
/**
 * Whether `box` runs beside a row: it reaches over the row's glyphs by more than OVER. A box of two lines centred on a
 * row 12 points from the next, over a third of that next row, set its second line level with it.
 */
const besideRow = (box: Rect, r: Row): boolean =>
  Math.min(box.bottom, r.bottom) - Math.max(box.top, r.top) > OVER;

/** The rows other than `target`'s that `box` runs beside: the rows a reader may take it to be about. */
export const othersBeside = (rows: readonly Row[], target: Rect, box: Rect): Row[] =>
  rows.filter(
    (r) => besideRow(box, r) && !(r.mid >= target.top - ROW && r.mid <= target.bottom + ROW),
  );

/** Words cut at a word's end within the most a receipt quotes. */
export function quoted(text: string): string {
  if (text.length <= QUOTED) return text;
  const cut = text.slice(0, QUOTED);
  const end = cut.lastIndexOf(" ");
  return `${(end > QUOTED / 2 ? cut.slice(0, end) : cut).trimEnd()}…`;
}

/** The row `box`'s first line of text is level with, and the other rows its height reaches beside. */
export function levelOf(
  page: PageModel,
  box: Rect,
): { readonly level: string | null; readonly beside: readonly string[] } {
  const rows = rowsOf(page);
  const y = firstLine(box);
  const level = rows.find((r) => y >= r.top - ROW && y <= r.bottom + ROW) ?? null;
  const beside = rows.filter((r) => r !== level && besideRow(box, r));
  return {
    level: level === null ? null : quoted(level.text),
    beside: beside.map((r) => quoted(r.text)),
  };
}
