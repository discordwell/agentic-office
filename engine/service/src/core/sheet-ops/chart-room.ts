// What a chart's frame covers on its sheet: the other charts it lies over and the filled cells under it. A frame's
// anchor ends at the top left of the cell after its last, as ao and the generators write it with no offset, so the
// model's anchor area (core/sml/charts.ts) reaches one row and one column past what it draws; this reads it back.
import { formatA1, type Area } from "@agentic-office/types";
import type { ChartModel, SheetModel } from "../sml/index.ts";

export interface Covered {
  /** The charts it lies over, by number. */
  readonly charts: readonly ChartModel[];
  /** How many filled cells it lies over, and the range around them; null for none. */
  readonly cells: { readonly count: number; readonly at: string } | null;
}

/** The cells a chart's frame draws over; null for one with no cell anchor. */
export function drawnArea(c: ChartModel): Area | null {
  const a = c.at;
  if (a === null) return null;
  return {
    top: a.top,
    left: a.left,
    bottom: Math.max(a.top, a.bottom - 1),
    right: Math.max(a.left, a.right - 1),
  };
}

const meets = (a: Area, b: Area): boolean =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

/** What a frame over `area` covers on `sheet`, leaving out its own chart, number `own`. */
export function coveredBy(sheet: SheetModel, area: Area, own: number | null = null): Covered {
  const charts = sheet.charts.filter((c) => {
    const d = drawnArea(c);
    return c.n !== own && d !== null && meets(d, area);
  });
  let count = 0;
  const box = { top: Infinity, left: Infinity, bottom: 0, right: 0 };
  for (let row = area.top; row <= area.bottom; row++)
    for (const c of sheet.cells.row(row)) {
      if (c.at.col < area.left || c.at.col > area.right || c.input.kind === "empty") continue;
      count++;
      box.top = Math.min(box.top, row);
      box.left = Math.min(box.left, c.at.col);
      box.bottom = Math.max(box.bottom, row);
      box.right = Math.max(box.right, c.at.col);
    }
  return { charts, cells: count === 0 ? null : { count, at: formatA1(box, null) } };
}

/** `area` moved down past what it covers, a row clear of it, until it covers nothing. */
export function clearOf(sheet: SheetModel, area: Area): Area {
  let at = area;
  for (;;) {
    const c = coveredBy(sheet, at);
    if (c.charts.length === 0 && c.cells === null) return at;
    const below = Math.max(
      ...c.charts.map((x) => drawnArea(x)?.bottom ?? at.top),
      ...(c.cells === null ? [] : [lastFilled(sheet, at)]),
    );
    const top = below + 2;
    at = { ...at, top, bottom: top + (at.bottom - at.top) };
  }
}

/** The last row of `area` that holds a filled cell. */
function lastFilled(sheet: SheetModel, area: Area): number {
  for (let row = area.bottom; row >= area.top; row--)
    if (
      sheet.cells
        .row(row)
        .some((c) => c.at.col >= area.left && c.at.col <= area.right && c.input.kind !== "empty")
    )
      return row;
  return area.top;
}
