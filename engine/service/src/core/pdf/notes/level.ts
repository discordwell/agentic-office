// The page's rows a printed note's box sits beside: the row level with its first line of text, and the other rows its
// height reaches beside. A margin box four lines tall beside a table's row reads as about the rows under it too, so
// the receipt names them.
import type { Rect } from "@agentic-office/types";
import { displaySize, type PageModel } from "../read/index.ts";

/** Lines whose middles are this close, in points, are one row. */
const ROW = 2;
/** How far, in points, a box may reach over a row's glyphs and still sit beside the rows around it alone. */
const OVER = 1;
/** The height of a note's icon, and the first of a taller box's: what is level with a line. */
const BAND = 24;
/** The most of a row's words a receipt quotes. */
const QUOTED = 48;

export interface Row {
  readonly top: number;
  readonly bottom: number;
  readonly mid: number;
  /** Its first word's left and its last word's right. */
  readonly x0: number;
  readonly x1: number;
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
    x0: Math.min(...g.map((l) => l.r.x0)),
    x1: Math.max(...g.map((l) => l.r.x1)),
    text: [...g]
      .sort((a, b) => a.r.x0 - b.r.x0)
      .map((l) => l.text)
      .join(" "),
  }));
}

/** How far down its page a box's top is, in percent, as a new note's line gives a height. */
export const percentDown = (page: PageModel, box: Rect): number =>
  Math.min(100, Math.max(0, Math.round((100 * box.top) / displaySize(page).h)));

/**
 * The words of the seen line level with the top of a note's box: the nearest across of those its middle is on, else the
 * one it reaches beside most; null where it is level with none.
 */
export function levelLine(page: PageModel, box: Rect): string | null {
  const bottom = Math.min(box.bottom, box.top + BAND);
  const y = (box.top + bottom) / 2;
  const across = (r: Rect): number => Math.max(0, box.x0 - r.x1, r.x0 - box.x1);
  const over = (r: Rect): number => Math.min(bottom, r.bottom) - Math.max(box.top, r.top);
  const lines = page.lines.filter((l) => l.dir === 0 && !l.invisible && l.text.trim() !== "");
  const level =
    lines
      .filter((l) => y >= l.rect.top - ROW && y <= l.rect.bottom + ROW)
      .sort((a, b) => across(a.rect) - across(b.rect))[0] ??
    lines.filter((l) => over(l.rect) > OVER).sort((a, b) => over(b.rect) - over(a.rect))[0];
  return level?.text.trim() ?? null;
}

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

/** Whether `box` runs beside none of `rows`. */
export const besideNone = (rows: readonly Row[], box: Rect): boolean =>
  !rows.some((r) => besideRow(box, r));

/** Whether a box `h` high could run beside none of `rows` and still reach into the band from `top` to `bottom`. */
export function roomBetween(rows: readonly Row[], top: number, bottom: number, h: number): boolean {
  let at = -Infinity;
  for (const r of [...rows].sort((a, b) => a.top - b.top)) {
    if (r.top - at + 2 * OVER >= h && at < bottom && r.top > top) return true;
    at = Math.max(at, r.bottom);
  }
  return at < bottom;
}

/** Words cut at a word's end within the most a receipt quotes. */
export function quoted(text: string): string {
  if (text.length <= QUOTED) return text;
  const cut = text.slice(0, QUOTED);
  const end = cut.lastIndexOf(" ");
  return `${(end > QUOTED / 2 ? cut.slice(0, end) : cut).trimEnd()}…`;
}

/**
 * The row the middle of `box`'s first line of text, at `y`, is level with, the points across from that row's words to
 * the box, and the other rows its height reaches beside, but those of `own`, the marked words' and their sentence's.
 */
export function levelOf(
  page: PageModel,
  box: Rect,
  y: number,
  own: readonly (typeof box)[] = [],
): { readonly level: string | null; readonly across: number; readonly beside: readonly string[] } {
  const rows = rowsOf(page);
  const level = rows.find((r) => y >= r.top - ROW && y <= r.bottom + ROW) ?? null;
  const ownRow = (r: Row): boolean => own.some((o) => r.mid >= o.top && r.mid <= o.bottom);
  const beside = rows.filter((r) => r !== level && besideRow(box, r) && !ownRow(r));
  return {
    level: level === null ? null : quoted(level.text),
    across: level === null ? 0 : Math.max(0, box.x0 - level.x1, level.x0 - box.x1),
    beside: beside.map((r) => quoted(r.text)),
  };
}
