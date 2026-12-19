// A table whose foot runs past its place: the foot of the placeholder it fills, as its layout or master places it, or
// the slide's foot for a table in none. Its flag names what keeps it inside: the largest whole text size, down to
// LEAST_PT, at which its rows' text fits the height from its top to that foot (a table's rows take their text's
// height when its size changes), and the fewest rows off its end that leave the others inside.
import type { DeckFlag, FontMetricsSource } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { layoutBody } from "../fit/layout.ts";
import { inheritedBox } from "../pml/match.ts";
import {
  effectiveRun,
  layoutOf,
  masterOf,
  matchPlaceholder,
  type DeckModel,
  type PieceModel,
  type SlideModel,
  type TableCell,
} from "../pml/index.ts";

/** A foot within this of its place's is its place's, as rounding leaves it: 0.05 in. */
const SLACK = 45_720;
/** The least text size the flag names; under it, rows on another slide keep the table inside. */
const LEAST_PT = 12;

type Table = NonNullable<PieceModel["table"]>;

/** The foot of the table's place: its placeholder's, else the slide's. */
function placeFoot(deck: DeckModel, slide: SlideModel, p: PieceModel) {
  const ph = p.placeholder;
  const box =
    ph === null
      ? null
      : (inheritedBox(matchPlaceholder(layoutOf(deck, slide), masterOf(deck, slide), ph))?.box ?? null);
  const own = box === null ? deck.size.cy : Math.min(box.y + box.h, deck.size.cy);
  return { foot: own, slide: box === null };
}

/** The largest size a cell's text is drawn at, its end marks' where it has no words; null where none reads. */
function sizeOf(deck: DeckModel, slide: SlideModel, path: readonly number[], r: number, c: number, cell: TableCell) {
  const at = { piece: path, cell: [r, c] as const };
  const sizes = cell.text.paragraphs.flatMap((para, i) =>
    Array.from({ length: para.runs.length + 1 }, (_, j) => effectiveRun(deck, slide, at, i, j).sizePt),
  );
  return sizes.length === 0 ? null : Math.max(...sizes);
}

/** Each row's height: as drawn, or with every cell's text at `pt` points and the rows as tall as that text. */
function rowsAt(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
  table: Table,
  fonts: FontMetricsSource,
  pt: number | null,
): number[] {
  return table.rows.map((row, r) => {
    let tallest: number = pt === null ? row.h : 0;
    for (const [c, cell] of row.cells.entries()) {
      if (cell.hMerge || cell.vMerge || cell.rowSpan > 1) continue;
      const w = table.cols.slice(c, c + cell.gridSpan).reduce((s, x) => s + x, 0);
      const own = pt === null ? null : sizeOf(deck, slide, path, r, c, cell);
      const options = own === null || pt === null ? {} : { scale: (pt / own) * 100 };
      const box = { x: 0 as Emu, y: 0 as Emu, w: w as Emu, h: row.h };
      const at = { piece: path, cell: [r, c] as const };
      const l = layoutBody(cell.text, box, deck, slide, at, fonts, options);
      if (l.status !== "not_computed") tallest = Math.max(tallest, l.needs);
    }
    return tallest;
  });
}

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

/** The flag of a top-level table at `path` drawn as `drawn` when its foot runs past its place; null when it does not. */
export function pastPlace(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
  p: PieceModel,
  drawn: Box,
  fonts: FontMetricsSource,
): DeckFlag | null {
  const table = p.table;
  if (table === null || p.rotation !== 0) return null;
  const place = placeFoot(deck, slide, p);
  const by = drawn.y + drawn.h - place.foot;
  if (by <= SLACK) return null;
  const room = place.foot - drawn.y;
  const sizes = table.rows.flatMap((row, r) =>
    row.cells.flatMap((cell, c) => sizeOf(deck, slide, path, r, c, cell) ?? []),
  );
  let pt: number | null = null;
  for (let n = Math.ceil(Math.max(0, ...sizes)) - 1; room > 0 && n >= LEAST_PT; n--)
    if (sum(rowsAt(deck, slide, path, table, fonts, n)) <= room) {
      pt = n;
      break;
    }
  const heights = rowsAt(deck, slide, path, table, fonts, null);
  // Its header row and one row under it stay.
  let rows: number | null = null;
  for (let k = 1; room > 0 && k <= heights.length - 2; k++)
    if (sum(heights.slice(0, heights.length - k)) <= room) {
      rows = k;
      break;
    }
  return { flag: "past_place", by: by as Emu, foot: place.foot as Emu, slide: place.slide, pt, rows };
}
