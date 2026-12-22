// Where a new line goes on its page: under the line it follows and at that line's left, right or middle, or at the
// place it says; broken where it runs past the side of the text; and never over words, rules or pictures the page
// has, over a field or a note, or off the paper.
import type { Rect } from "@agentic-office/types";
import { displaySize, isGenerated, type PageModel, type PdfModel } from "../read/index.ts";
import type { Page } from "../words/page.ts";
import type { Side } from "../words/side.ts";
import type { SetRun } from "./choose.ts";
import { breaks } from "./script.ts";
import { movedRect } from "./shift.ts";

/** One line of letters as it stands: its first baseline point in display space, its width. */
export interface PlacedRow {
  readonly runs: readonly SetRun[];
  readonly x: number;
  readonly base: number;
  readonly width: number;
}
/** What a line's letters reach over and under its baseline, in sizes. */
const [OVER, UNDER] = [0.88, 0.24];
/** The least room between a new line and the page's print, in sizes, and between it and the paper's side, in points. */
const CLEAR = 0.12;
const EDGE = 18;

export const boxOfRow = (r: PlacedRow, size: number): Rect => ({
  x0: r.x,
  x1: r.x + r.width,
  top: r.base - OVER * size,
  bottom: r.base + UNDER * size,
});

const widthOf = (letters: SetRun["letters"], size: number): number => letters.reduce((n, l) => n + l.w * size, 0);

/** Letters in rows no wider than `room`, blanks at a row's end left out; null where one word is wider. */
export function rowsOf(runs: readonly SetRun[], size: number, room: number): (readonly SetRun[])[] | null {
  const all = runs.flatMap((r) => r.letters.map((l) => ({ r, l })));
  const ends = breaks(all.map((x) => x.l.ch));
  const rows: (typeof all)[] = [];
  let from = 0;
  while (from < all.length) {
    let [w, end] = [0, from];
    for (let k = from; k < all.length; k++) {
      const l = all[k]?.l;
      w += (l?.w ?? 0) * size;
      if (w > room + 0.01 && l?.ch !== " ") break;
      if (k + 1 === all.length || ends.has(k + 1)) end = k + 1;
    }
    if (end === from) return null;
    const row = all.slice(from, end);
    while (row.at(-1)?.l.ch === " ") row.pop();
    rows.push(row);
    from = end;
  }
  return rows.map((row) => {
    const out: { font: SetRun["font"]; letters: SetRun["letters"][number][] }[] = [];
    for (const { r, l } of row) {
      const last = out.at(-1);
      if (last?.font === r.font) last.letters.push(l);
      else out.push({ font: r.font, letters: [l] });
    }
    return out;
  });
}

/** Rows as wide as `room`, their blanks made wider, but for the last and one that has none or far too little. */
export function filled(rows: readonly (readonly SetRun[])[], room: number, size: number): (readonly SetRun[])[] {
  return rows.map((row, k) => {
    const blanks = row.reduce((n, r) => n + r.letters.filter((l) => l.ch === " ").length, 0);
    const more = blanks === 0 ? 0 : (room - rowWidth(row, size)) / size / blanks;
    if (k === rows.length - 1 || more <= 0 || more > 1) return row;
    return row.map((r) => ({ ...r, letters: r.letters.map((l) => (l.ch === " " ? { ...l, w: l.w + more, more } : l)) }));
  });
}

export const rowWidth = (row: readonly SetRun[], size: number): number =>
  row.reduce((n, r) => n + widthOf(r.letters, size), 0);

const overlap = (a: Rect, b: Rect): boolean => a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;
const holds = (a: Rect, b: Rect): boolean => a.x0 <= b.x0 && a.x1 >= b.x1 && a.top <= b.top && a.bottom >= b.bottom;

/** What a page has that no new word may stand on. */
export class Taken {
  private readonly rects: Rect[];
  private readonly grounds: Rect[];
  private readonly paper: { readonly w: number; readonly h: number };
  constructor(p: Page, model: PdfModel) {
    this.paper = displaySize(p.page);
    const chars = p.chars.filter((c) => !isGenerated(c) && c.ch.trim() !== "").map((c) => c.rect);
    const drawn = p.objects.filter((o) => o.kind !== "text" && o.kind !== "form").map((o) => o.rect);
    const notes = model.notes.filter((n) => n.page === p.page.key).map((n) => movedRect(p.moves, n.rect));
    const fields = (model.form?.fields ?? []).flatMap((f) => f.widgets.filter((w) => w.page === p.page.key).map((w) => w.rect));
    this.rects = [...chars, ...notes, ...fields];
    this.grounds = drawn;
  }
  add(r: Rect): void {
    this.rects.push(r);
  }
  /** What a box would stand on or off: words, a line or a picture's edge, the paper's side; null for free paper. */
  under(box: Rect, size: number): Rect | "edge" | null {
    if (box.x0 < EDGE || box.top < EDGE || box.x1 > this.paper.w - EDGE || box.bottom > this.paper.h - EDGE) return "edge";
    const room = CLEAR * size;
    const wide = { x0: box.x0 - room, x1: box.x1 + room, top: box.top - room, bottom: box.bottom + room };
    // A ground the whole box lies on, as a coloured panel, is what it is printed on.
    return this.rects.find((r) => overlap(wide, r)) ?? this.grounds.find((r) => overlap(wide, r) && !holds(r, box)) ?? null;
  }
}

/** The text's sides on the page, or where it has none on the pages of its size, or an inch in. */
export function textArea(model: PdfModel, page: PageModel): Rect {
  const { w, h } = displaySize(page);
  const boxes = (p: PageModel): Rect[] =>
    p.blocks.filter((b) => !["header", "footer", "page_number", "form_area"].includes(b.kind)).map((b) => b.rect);
  const same = (p: PageModel): boolean => {
    const s = displaySize(p);
    return Math.abs(s.w - w) < 1 && Math.abs(s.h - h) < 1;
  };
  const own = boxes(page);
  const all = own.length > 0 ? own : model.pages.filter(same).flatMap(boxes);
  if (all.length === 0) return { x0: 72, x1: w - 72, top: 72, bottom: h - 72 };
  const [x0, top] = [Math.min(...all.map((r) => r.x0)), Math.min(...all.map((r) => r.top))];
  // A page's text is as far from the paper's one side as from the other, whatever its lines' ends.
  const x1 = Math.max(...all.map((r) => r.x1), w - x0);
  return { x0: Math.max(EDGE, x0), x1: Math.min(w - EDGE, x1), top: Math.max(EDGE, top), bottom: Math.max(h - Math.max(EDGE, top), ...all.map((r) => r.bottom)) };
}

export interface Spot {
  readonly side: Side;
  /** The side's x, or the middle's. */
  readonly x: number;
  readonly room: number;
  /** The first row's baseline. */
  readonly base: number;
}

/** The rows of a line at a spot, one under the other by `step`. */
export function placedAt(rows: readonly (readonly SetRun[])[], size: number, step: number, s: Spot): PlacedRow[] {
  return rows.map((runs, k) => {
    const width = rowWidth(runs, size);
    const x = s.side === "right" ? s.x - width : s.side === "centre" ? s.x - width / 2 : s.x;
    return { runs, width, x, base: s.base + k * step };
  });
}

/** How far down the paper the rows would stand free, the next place down first, in whole percents; null: nowhere. */
export function freeDown(taken: Taken, rows: readonly PlacedRow[], size: number, h: number): number | null {
  const [first] = rows;
  if (first === undefined) return null;
  const at = Math.round((100 * (first.base - OVER * size)) / h);
  const tries = Array.from({ length: 99 }, (_, k) => k + 1).sort((a, b) => (a < at ? 100 + at - a : a - at) - (b < at ? 100 + at - b : b - at));
  return (
    tries.find((percent) => {
      const by = baseAt(percent, h, size) - first.base;
      return rows.every((r) => taken.under(boxOfRow({ ...r, base: r.base + by }, size), size) === null);
    }) ?? null
  );
}

/** The baseline of a line whose top is `percent` of the paper down. */
export const baseAt = (percent: number, h: number, size: number): number => (percent / 100) * h + OVER * size;
