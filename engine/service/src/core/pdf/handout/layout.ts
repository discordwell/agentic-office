// Where a handout puts its slides, in points from the sheet's bottom left as PDF draws: the slides of a sheet in a
// grid read across then down, each fitted whole to its cell with its shape kept, its number small at its top left;
// with lines for notes, three a sheet take the lines beside each slide and any other count under it, ruled at a
// spacing a pen writes in. Margins are ones a printer keeps. Pure: no PDF is read or written here.
import type { HandoutPaper, SlidesPerPage } from "@agentic-office/types";

/** Portrait sheets, in points. */
export const PAPER: Readonly<Record<HandoutPaper, readonly [number, number]>> = {
  Letter: [612, 792],
  A4: [595.28, 841.89],
};

/** 0.6 in on every side: inside what any printer keeps clear, with room for a slide's number. */
export const MARGIN = 43.2;
/** Between cells, and between a slide and its lines. */
const GAP = 21.6;
/** 8 mm between ruled lines. */
export const LINE_SPACING = 22.68;
/** Under a slide, the lines take at least this share of the cell. */
const UNDER_SHARE = 0.42;
/** Beside lines, a slide takes at most this share of the cell's width: the lines keep about 6 cm. */
const BESIDE_SHARE = 0.58;

const GRID: Readonly<Record<SlidesPerPage, readonly [number, number]>> = {
  1: [1, 1],
  2: [1, 2],
  3: [1, 3],
  4: [2, 2],
  6: [2, 3],
  9: [3, 3],
};

export interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

export interface Rule {
  readonly x0: number;
  readonly x1: number;
  readonly y: number;
}

/** One slide on a sheet: the slide's index in the drawn pages, its box, its lines. */
export interface Placed {
  readonly slide: number;
  readonly box: Box;
  readonly rules: readonly Rule[];
}

export interface HandoutLayout {
  readonly size: readonly [number, number];
  readonly sheets: readonly (readonly Placed[])[];
  /** Ruled lines beside or under each slide: the same for every slide. */
  readonly rulesEach: number;
  readonly rulesAt: "beside" | "under" | null;
}

export interface HandoutAsk {
  readonly perPage: SlidesPerPage;
  readonly lines: boolean;
  readonly paper: HandoutPaper;
}

/** The largest box of the slide's shape inside `w` by `h`. */
function fitted(slide: readonly [number, number], w: number, h: number): { w: number; h: number } {
  const s = Math.min(w / slide[0], h / slide[1]);
  return { w: slide[0] * s, h: slide[1] * s };
}

/** Lines from `top` down, LINE_SPACING apart, the first one spacing below it, none under `bottom`. */
function ruled(x0: number, x1: number, top: number, bottom: number): Rule[] {
  const n = Math.floor((top - bottom) / LINE_SPACING + 1e-6);
  return Array.from({ length: n }, (_, i) => ({ x0, x1, y: top - (i + 1) * LINE_SPACING }));
}

/** One cell's slide and lines: `cell` its room, `slide` the slide page's size. */
function inCell(cell: Box, slide: readonly [number, number], ask: HandoutAsk, i: number): Placed {
  const top = cell.y + cell.h;
  if (!ask.lines) {
    const f = fitted(slide, cell.w, cell.h);
    const box = { x: cell.x + (cell.w - f.w) / 2, y: cell.y + (cell.h - f.h) / 2, ...f };
    return { slide: i, box, rules: [] };
  }
  if (ask.perPage === 3) {
    const f = fitted(slide, (cell.w - GAP) * BESIDE_SHARE, cell.h);
    const box = { x: cell.x, y: top - f.h, ...f };
    return { slide: i, box, rules: ruled(cell.x + f.w + GAP, cell.x + cell.w, top, cell.y) };
  }
  const f = fitted(slide, cell.w, cell.h * (1 - UNDER_SHARE) - GAP / 2);
  const box = { x: cell.x + (cell.w - f.w) / 2, y: top - f.h, ...f };
  return { slide: i, box, rules: ruled(box.x, box.x + f.w, box.y - GAP / 2, cell.y) };
}

/** The handout of `count` slide pages, each `slide` points in size, on sheets of the paper asked. */
export function handoutLayout(
  count: number,
  slide: readonly [number, number],
  ask: HandoutAsk,
): HandoutLayout {
  const size = PAPER[ask.paper];
  const [cols, rows] = GRID[ask.perPage];
  const w = size[0] - 2 * MARGIN;
  const h = size[1] - 2 * MARGIN;
  const cellW = (w - (cols - 1) * GAP) / cols;
  const cellH = (h - (rows - 1) * GAP) / rows;
  const sheets: Placed[][] = [];
  for (let i = 0; i < count; i++) {
    const k = i % ask.perPage;
    if (k === 0) sheets.push([]);
    const col = k % cols;
    const row = Math.floor(k / cols);
    const cell = {
      x: MARGIN + col * (cellW + GAP),
      y: size[1] - MARGIN - (row + 1) * cellH - row * GAP,
      w: cellW,
      h: cellH,
    };
    sheets.at(-1)?.push(inCell(cell, slide, ask, i));
  }
  const first = sheets[0]?.[0];
  const rulesAt = !ask.lines ? null : ask.perPage === 3 ? "beside" : "under";
  return { size, sheets, rulesEach: first?.rules.length ?? 0, rulesAt };
}
