// The rules, bands and marks a page draws with each row of a table or each point of a list, and the lines under an
// entry's words: those of the row a new one is like stand by it too.
import type { Rect } from "@agentic-office/types";
import type { Page, PathAt } from "../words/page.ts";
import type { RowPaths } from "./open.ts";
import type { PlacedRow } from "./place.ts";
import { sizeOf, type RowAt } from "./rows.ts";

/** How far over and under a row its own rules and band may be, in sizes. */
const REACH = 1.6;
/** How far over and under its baseline a line under words is, in sizes, and the most it is thick, in points. */
const [OVER, UNDER, THICK] = [0.05, 0.35, 2];

/** Whether two shapes stand alike to two rows: as wide, as far over its first line and under its last. */
const alike = (a: Rect, r: RowAt, b: Rect, q: RowAt): boolean =>
  [a.x0 - b.x0, a.x1 - b.x1, a.top - r.first - (b.top - q.first), a.bottom - r.last - (b.bottom - q.last)].every((d) => Math.abs(d) < 1);

/** A new row of the page as it is set, its rows of letters and those of its title counted from its first baseline. */
export interface SetRow {
  readonly size: number;
  readonly rows: readonly PlacedRow[];
  readonly title: readonly PlacedRow[];
}

/** The lines drawn under a row's words. */
function linesUnder(p: Page, row: RowAt): PathAt[] {
  const size = sizeOf(p.page.lines[row.cells.flat()[0] ?? -1]);
  return p.paths.filter(
    ({ rect: r, drawn }) =>
      drawn.painted && r.bottom - r.top <= THICK && r.x1 - r.x0 > THICK && r.top > row.last - OVER * size && r.top < row.last + UNDER * size && r.x0 >= row.rect.x0 - 2 && r.x1 <= row.rect.x1 + 2,
  );
}

/** Lines under a new entry as under the row it is like, all of it or its title alone. */
function underlines(lines: readonly PathAt[], row: RowAt, set: SetRow, by: number): RowPaths["copies"] {
  const [of] = lines.toSorted((a, b) => b.rect.x1 - b.rect.x0 - (a.rect.x1 - a.rect.x0));
  if (of === undefined) return [];
  const whole = Math.min(...lines.map((x) => x.rect.x0)) < row.rect.x0 + 3 && Math.max(...lines.map((x) => x.rect.x1)) > row.rect.x1 - 3;
  return (whole ? set.rows : set.title).map((r) => ({ of, to: { x0: r.x, x1: r.x + r.width, top: of.rect.top + by + r.base, bottom: of.rect.bottom + by + r.base } }));
}

/** The band of the row over the last one, which a row after that has where a table's bands take turns; the first is its heading's. */
function bandOver(painted: readonly PathAt[], of: PathAt, row: RowAt, rows: readonly RowAt[]): { readonly of: PathAt; readonly off: number } | null {
  const over = rows.length > 2 ? rows[rows.length - 2] : undefined;
  const band = over === undefined || rows[0] === over ? undefined : painted.find((y) => alike(of.rect, row, y.rect, over));
  return band === undefined || over === undefined ? null : { of: band, off: row.first - over.first };
}

/** What `row` has that others of `rows` have too, for a new row `by` under it; `goes`: the row itself goes down. */
export function pathsOfRow(p: Page, row: RowAt, rows: readonly RowAt[], set: SetRow, by: number, goes: boolean): RowPaths {
  const { size } = set;
  const painted = p.paths.filter((x) => x.drawn.painted);
  const lines = row.table ? [] : linesUnder(p, row);
  // Words of other widths have lines under them of other widths.
  const words = lines.some((x) => !rows.some((q) => q !== row && painted.some((y) => alike(x.rect, row, y.rect, q)))) ? new Set(lines) : new Set<PathAt>();
  const own = painted.filter((x) => !words.has(x) && x.rect.top >= row.first - (REACH + 1) * size && x.rect.bottom >= row.first - REACH * size && x.rect.top <= row.last + REACH * size && x.rect.bottom <= row.last + REACH * size);
  const repeated = new Set(own.filter((x) => rows.some((q) => q !== row && painted.some((y) => alike(x.rect, row, y.rect, q)))));
  const kept = new Set([...repeated, ...words]);
  const last = set.rows.at(-1)?.base ?? 0;
  const box = (x: PathAt): boolean => x.rect.bottom - x.rect.top > THICK;
  const copies = [...repeated].map((of) => {
    const from = box(of) && rows.at(-1) === row ? (bandOver(painted, of, row, rows) ?? { of, off: 0 }) : { of, off: 0 };
    const { top, bottom } = from.of.rect;
    return { of: from.of, to: { ...from.of.rect, top: top + from.off + by, bottom: bottom + from.off + by + (box(of) ? last : 0) } };
  });
  return { stay: goes ? new Set() : kept, move: goes ? kept : new Set(), copies: [...copies, ...underlines([...words], row, set, by)] };
}
