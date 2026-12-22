// Where a composed op's pieces go: rows down the area, each row's parts across it by share, and each part's pieces in
// a row, a column or a grid, with a join's slot between two pieces of a row. Widths are known before any text is
// measured; heights come from what the text needs (plan.ts). All in EMU, rounded down.
import type {
  Box,
  ChartFill,
  Emu,
  PartArrange,
  PartTable,
  PieceJoin,
  ShapeRow,
  ShapeWords,
} from "@agentic-office/types";

export const box = (x: number, y: number, w: number, h: number): Box => ({
  x: Math.round(x) as Emu,
  y: Math.round(y) as Emu,
  w: Math.max(1, Math.floor(w)) as Emu,
  h: Math.max(1, Math.floor(h)) as Emu,
});

/** One part of the op, flattened: its row, its pieces' indices in the op's shapes, and how it lays them out. */
export interface Part {
  readonly row: number;
  readonly pieces: readonly number[];
  readonly arrange: PartArrange;
  readonly columns: number;
  readonly join: PieceJoin | null;
  readonly title: ShapeWords | null;
  readonly share: number;
  /** A table or a chart in the part's place (frames.ts). */
  readonly table: PartTable | null;
  readonly chart: ChartFill | null;
}

/** The op's parts in order; a part with no arrange lays out a row. */
export function partsOf(rows: readonly ShapeRow[]): Part[] {
  const out: Part[] = [];
  let next = 0;
  rows.forEach((r, row) => {
    for (const p of r.parts) {
      const pieces = Array.from({ length: p.count }, (_, k) => next + k);
      next += p.count;
      const arrange = p.arrange ?? "row";
      const n = Math.max(1, p.count);
      out.push({
        row,
        pieces,
        arrange,
        columns: arrange === "grid" ? Math.min(n, p.columns ?? Math.ceil(Math.sqrt(n))) : 1,
        join: p.join,
        title: p.title,
        share: p.share ?? 1,
        table: p.table,
        chart: p.chart,
      });
    }
  });
  return out;
}

/** Each part's left edge and width in a row of width `w` from `x`, by share, `gap` apart. */
export function across(
  parts: readonly Part[],
  x: number,
  w: number,
  gap: number,
): [number, number][] {
  const total = parts.reduce((s, p) => s + p.share, 0);
  const free = w - gap * (parts.length - 1);
  let at = x;
  return parts.map((p) => {
    const width = (free * p.share) / total;
    const here: [number, number] = [at, width];
    at += width + gap;
    return here;
  });
}

/** The width of a join's slot between two pieces of a row. */
export const joinWidth = (join: PieceJoin | null, k: number): number =>
  join === null ? 0 : Math.round((join === "arrow" ? 0.55 : 0.5) * 914_400 * Math.min(k, 1.2));

/** The space between a column's cards: a list's rows sit closer than the parts and rows of the op. */
const LIST_GAP = Math.round(0.15 * 914_400);
/**
 * The space between a part's cells, the op's `gap` when it sends one. `overhang`: how far a badge stands above its card,
 * which in a column has as much space again above it, clear of the card over it.
 */
export const gapOf = (p: Part, sent: number | null | undefined, gap: number, overhang: number): number =>
  sent ?? (p.arrange === "column" ? Math.max(LIST_GAP, 2 * overhang) : gap);

/** Grid columns and rows of a part's pieces. */
export function shapeOf(p: Part): { readonly cols: number; readonly rows: number } {
  const n = Math.max(1, p.pieces.length);
  if (p.arrange === "column") return { cols: 1, rows: n };
  if (p.arrange === "grid") return { cols: p.columns, rows: Math.ceil(n / p.columns) };
  return { cols: n, rows: 1 };
}

/** The width of one cell of a part `w` wide. */
export function cellWidth(p: Part, w: number, gap: number, k: number): number {
  const { cols } = shapeOf(p);
  const between = p.arrange === "row" && p.join !== null ? joinWidth(p.join, k) : gap;
  return (w - between * (cols - 1)) / cols;
}

/** Every cell of a part laid in `area` (its title already above it), cells `h` tall, and the joins' slots. */
export function cellsOf(
  p: Part,
  area: Box,
  h: number,
  gap: number,
  k: number,
): { readonly cells: Box[]; readonly joins: Box[] } {
  const { cols } = shapeOf(p);
  const joined = p.arrange === "row" && p.join !== null;
  const between = joined ? joinWidth(p.join, k) : gap;
  const w = cellWidth(p, area.w, gap, k);
  const cells = p.pieces.map((_, i) =>
    box(area.x + (i % cols) * (w + between), area.y + Math.floor(i / cols) * (h + gap), w, h),
  );
  const joins = joined ? cells.slice(1).map((c) => box(c.x - between, area.y, between, h)) : [];
  return { cells, joins };
}
