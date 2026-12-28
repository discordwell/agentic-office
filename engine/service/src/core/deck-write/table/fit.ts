// A table's columns sized again: after a column is added or deleted, and when deck.table's `table` op asks, the
// columns share the table's width by their text, measured by core/fit as a new table's are (measure.ts). `width`
// first sets the table to its content area's width and left edge, or to a width; `widths` sets each column. After
// every op the rows are even where their text allows (rows.ts); a table that ran past its place comes back inside it
// where its text at the `widths` set fits it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import { areaOf } from "../../pieces/aside.ts";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import type { DeckWork } from "../work.ts";
import type { Grid } from "./grid.ts";
import { columnWidths, type Drawn } from "../../pieces/columns.ts";
import { fitWidths } from "../../pieces/fit-widths.ts";
import { roomInPlace } from "../../pieces/past-place.ts";
import { rowHeights } from "./measure.ts";
import { evenRows, footerTop, roomOf, type Rows } from "./rows.ts";

export interface Fit {
  /** "column": a column was added or deleted; "asked": deck.table's `table` op. */
  readonly why: "column" | "asked";
  readonly width: Emu | "content" | null;
  readonly widths: readonly Emu[] | null;
  /** The op that set it, for a refusal's path. */
  readonly index: number;
}

/** A held table as sizing reads it: the grid the batch made, and the piece and path it had in the draft. */
export interface Sizing {
  readonly fit: Fit;
  /** Its widths are set to the sized ones. */
  readonly grid: Grid;
  readonly slide: SlideModel;
  readonly piece: PieceModel;
  readonly path: readonly number[];
}

export interface Sized {
  readonly widths: readonly Emu[];
  readonly heights: readonly Emu[];
  /** The table's new left edge; null where it stays. */
  readonly x: Emu | null;
  /** What the receipt says of the sizing. */
  readonly said: string;
  readonly narrow: boolean;
  readonly approximate: boolean;
}

/**
 * The table with its rows and columns as they are, for one that nobody asked to size (DocPolicy.onlyAsked): a new row is as tall as
 * the one it was put beside, or as its text needs; a new column as wide as the one beside it, and the others narrower,
 * each in its part, only where the table would else run further to the right than it did and than it stands from the left.
 */
export function asPut(w: DeckWork, s: Omit<Sizing, "fit">, drawn: Drawn): Sized {
  const { grid, piece } = s;
  const was = sum(piece.table?.cols ?? []);
  const total = sum(grid.widths);
  const most = Math.max(piece.box.x + was, w.state.deck.size.cx - piece.box.x) - piece.box.x;
  const part = total > was && total > most ? Math.max(was, most) / total : 1;
  const widths = grid.widths.map((x) => Math.round(x * part) as Emu);
  grid.widths = [...widths];
  const need = rowHeights(drawn, widths, 0, w.ctx.fonts);
  const heights = grid.rows.map((r, i) => Math.round(r.origin === null ? Math.max(r.h, need[i] ?? 0) : r.h) as Emu);
  return { widths, heights, x: null, said: "", narrow: false, approximate: false };
}

/** The table's own sizes as its grid holds them: a change that resizes nothing (a header row marked). */
export const asDrawn = (g: Grid): Sized => ({
  widths: g.widths.map((x) => Math.round(x) as Emu),
  heights: g.rows.map((r) => Math.round(r.h) as Emu),
  x: null,
  said: "",
  narrow: false,
  approximate: false,
});

const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);
const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);
const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** The table's width and left edge the fit asks for, with the words for it, or the refusal. */
function widthOf(
  w: DeckWork,
  s: Sizing,
): { total: number; x: Emu | null; where: string } | RefusalReason {
  const total = sum(s.grid.widths.map(Math.round));
  const at = `ops[${s.fit.index}].width`;
  if (s.fit.width === null) return { total, x: null, where: `its ${inches(total)} in` };
  if (s.fit.width !== "content")
    return { total: s.fit.width, x: null, where: `${inches(s.fit.width)} in, its new width` };
  if (s.path.length > 1) return invalid(at, "a table inside a group", "a width in inches");
  const area = areaOf(w.state.deck, s.slide, s.piece);
  if (area === null)
    return invalid(at, "the slide's layout and master have no content area", "a width in inches");
  return {
    total: area.w,
    x: area.x,
    where: `the content area's ${inches(area.w)} in, from x ${inches(area.x)}`,
  };
}

/** The columns' widths, the rows' heights and the left edge after the fit, measured on the drawn grid. */
function sizeTable(w: DeckWork, s: Sizing, drawn: Drawn): Sized | RefusalReason {
  const fonts = w.ctx.fonts;
  const width = widthOf(w, s);
  if ("code" in width) return width;
  const n = s.grid.widths.length;
  const m = columnWidths(drawn, fonts);
  let widths: Emu[];
  let said: string;
  if (s.fit.widths !== null) {
    if (s.fit.widths.length !== n)
      return invalid(
        `ops[${s.fit.index}].widths`,
        `${s.fit.widths.length} widths`,
        `${n} widths, one per column the table has after this call`,
      );
    widths = [...s.fit.widths];
    said = `columns set to ${widths.map(inches).join(", ")} in`;
  } else {
    widths = fitWidths(m, width.total);
    said = `${s.fit.why === "column" ? "the columns" : "columns"} sized to their text across ${width.where}`;
  }
  const rows = rowsOf(w, s, rowHeights(drawn, widths, 0, fonts));
  return {
    widths,
    heights: rows.heights,
    x: width.x,
    said: `${said}; ${rows.said}`,
    narrow: s.fit.widths === null && sum(m.least) > width.total,
    approximate: m.approximate,
  };
}

/** The rows even where their text allows, in the room the table has on its slide. */
function rowsOf(w: DeckWork, s: Omit<Sizing, "fit"> & { readonly fit: Fit | null }, need: readonly number[]): Rows {
  const was = sum(s.piece.table?.rows.map((r) => r.h) ?? []);
  const footer = footerTop(w.state.deck, s.slide);
  const room = roomOf(s.piece.box.y, was, areaOf(w.state.deck, s.slide, s.piece), footer);
  const place = s.fit?.widths == null || s.path.length > 1 ? null : roomInPlace(w.state.deck, s.slide, s.piece);
  const to = place !== null && sum(need) <= place ? Math.min(room, place) : room;
  return evenRows(s.grid.rows, need, s.piece.table?.flags.firstRow ?? false, to);
}

/** The grid's widths and heights as its fit asks, the grid's widths set to them; with no fit, its rows measured again. */
export function gridSized(
  w: DeckWork,
  s: Omit<Sizing, "fit"> & { readonly fit: Fit | null },
  drawn: Drawn,
): Sized | RefusalReason {
  if (s.fit !== null) {
    const sized = sizeTable(w, { ...s, fit: s.fit }, drawn);
    if (!("code" in sized)) s.grid.widths = [...sized.widths];
    return sized;
  }
  const widths = s.grid.widths.map((x) => Math.round(x) as Emu);
  const rows = rowsOf(w, s, rowHeights(drawn, widths, 0, w.ctx.fonts));
  return {
    widths,
    heights: rows.heights,
    x: null,
    said: rows.said,
    narrow: false,
    approximate: false,
  };
}
