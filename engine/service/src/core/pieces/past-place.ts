// A table whose foot runs past its place: the foot of the placeholder it fills, as its layout or master places it, or
// the slide's foot for a table in none, or that stands under the one it names; or the top of the slide's date, footer
// or number where it runs into one, which stands where every slide has it. Its flag names what keeps it inside: other
// widths for its columns, each by its words (fit-widths.ts), where its text fits at its own size with them and not with
// those it has, and then nothing else; or the largest whole text size, down to LEAST_PT, at which its rows' text fits
// the height from its top to that foot (a table's rows take their text's height when its size or widths change), with
// other widths where they keep it STEPS points larger; and the fewest rows off its end that leave the others inside.
import type { DeckFlag, FontMetricsSource } from "@agentic-office/contracts";
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import { layoutBody } from "../fit/layout.ts";
import { columnWidths } from "./columns.ts";
import { fitWidths } from "./fit-widths.ts";
import { inheritedBox } from "../pml/match.ts";
import {
  layoutOf,
  masterOf,
  matchPlaceholder,
  type DeckModel,
  type PieceModel,
  type SlideModel,
} from "../pml/index.ts";
import { smallerInTable, type SmallerSize } from "./text-sizes.ts";

/** A foot within this of its place's is its place's, as rounding leaves it: 0.05 in. */
const SLACK = 45_720;

type Table = NonNullable<PieceModel["table"]>;

/** The foot of the table's place: its placeholder's, else the slide's. */
function placeFoot(deck: DeckModel, slide: SlideModel, p: PieceModel) {
  const ph = p.placeholder;
  const box =
    ph === null
      ? null
      : (inheritedBox(matchPlaceholder(layoutOf(deck, slide), masterOf(deck, slide), ph))?.box ?? null);
  const fills = box !== null && p.box.y < box.y + box.h - SLACK;
  return { foot: fills ? Math.min(box.y + box.h, deck.size.cy) : deck.size.cy, slide: !fills };
}

/** How far down from its top a top-level table may reach in its place. */
export const roomInPlace = (deck: DeckModel, slide: SlideModel, p: PieceModel): number =>
  placeFoot(deck, slide, p).foot - p.box.y;

/** A table with what its text is measured by. */
interface TableAt {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
  readonly table: Table;
  readonly fonts: FontMetricsSource;
}
type Sizes = SmallerSize["of"] | null;

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

/** The height each row's text needs in columns `cols` wide, at the sizes `of` gives, or those it has for null. */
function textHeights(t: TableAt, cols: readonly number[], of: Sizes): number[] {
  return t.table.rows.map((row, r) => {
    let tallest = 0;
    for (const [c, cell] of row.cells.entries()) {
      if (cell.hMerge || cell.vMerge || cell.rowSpan > 1) continue;
      const box = { x: 0 as Emu, y: 0 as Emu, w: wholeEmu(sum(cols.slice(c, c + cell.gridSpan))), h: row.h };
      const at = { piece: t.path, cell: [r, c] as const };
      const l = layoutBody(cell.text, box, t.deck, t.slide, at, t.fonts, of === null ? {} : { scale: 100, size: of });
      if (l.status !== "not_computed") tallest = Math.max(tallest, l.needs);
    }
    return tallest;
  });
}

const HUNDREDTH = 9_144;
/** So many points larger a text stays with other widths, or they are not named beside its size. */
const STEPS = 2;

/**
 * The columns' widths in inches as a line writes them, the table as wide as it is and each column as its words ask at
 * the sizes `of` gives; null where its longest words do not stand side by side in it.
 */
function byWords(t: TableAt, of: Sizes): number[] | null {
  const total = sum(t.table.cols);
  const m = columnWidths(t, t.fonts, of);
  if (sum(m.least) > total) return null;
  const out = fitWidths(m, total).map((x) => Math.ceil(x / HUNDREDTH));
  const widest = out.indexOf(Math.max(...out));
  const rest = Math.floor(total / HUNDREDTH + 0.01) - sum(out);
  return out.map((x, c) => (c === widest ? x + rest : x) / 100);
}

type Ways = Pick<Extract<DeckFlag, { flag: "past_place" }>, "widths" | "pt" | "upTo">;

/** The widths, or the text size with the widths it asks or without, that keep the table's text in `room`. */
function waysIn(t: TableAt, room: number): Ways {
  const fits = (cols: readonly number[], of: Sizes): boolean => sum(textHeights(t, cols, of)) <= room;
  const widthsAt = (of: Sizes): number[] | null => {
    const widths = byWords(t, of);
    return widths !== null && fits(widths.map((w) => w * 100 * HUNDREDTH), of) ? widths : null;
  };
  const own = fits(t.table.cols, null) ? null : widthsAt(null);
  if (own !== null) return { widths: own, pt: null };
  const sizes = smallerInTable(t, t.table);
  const at = sizes.findIndex(({ of }) => fits(t.table.cols, of));
  for (const s of at < 0 ? sizes : sizes.slice(0, Math.max(0, at - STEPS + 1))) {
    const widths = widthsAt(s.of);
    if (widths !== null) return { widths, ...sizeOf(s) };
  }
  const size = sizes[at];
  return size === undefined ? { pt: null } : sizeOf(size);
}

const sizeOf = ({ pt, upTo }: SmallerSize): Ways => ({ pt, ...(upTo === undefined ? {} : { upTo }) });

/** The fewest rows off the table's end that leave the others, as tall as they are drawn, in `room`: null for none. */
function rowsOff(t: TableAt, room: number): number | null {
  const text = textHeights(t, t.table.cols, null);
  const heights = t.table.rows.map((row, r) => Math.max(row.h, text[r] ?? 0));
  // Its header row and one row under it stay.
  for (let k = 1; k <= heights.length - 2; k++) if (sum(heights.slice(0, heights.length - k)) <= room) return k;
  return null;
}

/** The slide's date, footer or number a table runs into, by its placeholder's type, and its top. */
export interface FootPiece {
  readonly type: keyof typeof FOOT_NAMES;
  readonly top: number;
}
const FOOT_NAMES = { dt: "date", ftr: "footer", sldNum: "slide number" } as const;

/** The highest of `pieces`, those a table at `y` overlaps, that is a date, footer or number under its top; null for none. */
export function footUnder(pieces: readonly PieceModel[], y: number): FootPiece | null {
  const own = pieces.flatMap((p): FootPiece[] => {
    const type = p.placeholder?.type;
    return (type === "dt" || type === "ftr" || type === "sldNum") && p.box.y > y ? [{ type, top: p.box.y }] : [];
  });
  return own.toSorted((a, b) => a.top - b.top)[0] ?? null;
}

/**
 * The flag of a top-level table at `path` drawn as `drawn` when its foot runs past its place, or into the piece `under`
 * at the slide's foot; null when it does not.
 */
export function pastPlace(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
  p: PieceModel,
  drawn: Box,
  fonts: FontMetricsSource,
  under: FootPiece | null = null,
): DeckFlag | null {
  const table = p.table;
  if (table === null || p.rotation !== 0) return null;
  const own = placeFoot(deck, slide, p);
  const onto = under !== null && under.top < own.foot ? under : null;
  const place = onto === null ? own : { foot: onto.top, slide: false };
  const by = drawn.y + drawn.h - place.foot;
  if (by <= SLACK) return null;
  const t = { deck, slide, path, table, fonts };
  const room = place.foot - drawn.y;
  const ways = room > 0 ? waysIn(t, room) : { pt: null };
  // Other widths alone are the whole answer.
  const alone = ways.widths !== undefined && ways.pt === null;
  const rows = room > 0 && !alone ? rowsOff(t, room) : null;
  return { flag: "past_place", by: wholeEmu(by), foot: wholeEmu(place.foot), slide: place.slide, ...(onto === null ? {} : { onto: FOOT_NAMES[onto.type] }), ...ways, rows };
}
