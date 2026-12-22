// Column widths that keep short cells whole: a date, a name or an amount broken over two lines reads worse than a
// remark that wraps, so where a new table's line gives no widths, the columns of short cells get the room of the longest,
// the shortest first, while those of longer words keep enough to be read, and these share the rest.
import { lineWidth } from "./column-needs.ts";
import { overBy, wordFloors, type FitLook } from "./table-fit.ts";

/** A little room, in twentieths of a point, so that a cell that just fits stays on one line. */
const SPARE = 60;
/** The least a column of longer words keeps beside those of short cells, some 15 letters a line. */
const READ = 1500;
/** A column of short cells: one that takes no more than this part of the table for its longest line. */
const SHORT = 1 / 4;

/**
 * Each column's narrowest width, in twentieths of a point, for `rows` (the first a bold header row when `header`) in a
 * table `total` wide: its longest line with `sides`, its cells' side margins, where its cells are short or that is no
 * more than an equal share of what the shorter columns leave; else its longest word's.
 */
export function lineFloors(
  rows: readonly (readonly string[])[],
  { faces, points }: Pick<FitLook, "faces" | "points">,
  sides: number,
  total: number,
  header: boolean,
): number[] {
  const face = { ...(faces.latin === undefined ? {} : { font: faces.latin }), sz: String(points * 2) };
  const floors = wordFloors(rows, points);
  const lines = floors.map((_, k) =>
    Math.max(
      ...rows.map((r, i) => {
        const props = header && i === 0 ? { ...face, b: true } : face;
        return Math.max(...(r[k] ?? "").split("\n").map((t) => lineWidth(t.trim(), props)));
      }),
    ),
  );
  let left = total;
  const order = lines.map((x, k) => ({ k, need: x + sides + SPARE })).sort((a, b) => a.need - b.need);
  const out = [...floors];
  for (const [j, { k, need }] of order.entries()) {
    const others = order.slice(j + 1).reduce((a, x) => a + Math.max(READ, floors[x.k] ?? 0), 0);
    const short = need <= total * SHORT && need + others <= left;
    if (!short && need > left / (order.length - j)) break;
    out[k] = Math.max(need, floors[k] ?? 0);
    left -= out[k] ?? 0;
  }
  return overBy(out, total) > 0 ? floors : out;
}
