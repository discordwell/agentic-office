// A name for each thing two workbooks differ in, by which a join is told what of it to take.
import type { SheetModel } from "../sml/index.ts";
import type { CellDiff, SheetDiff } from "./diff.ts";
import type { Reordered } from "./line-map.ts";
import { isWithin, type Strip } from "./sheet-map.ts";

export type Axis = "rows" | "cols";

/** Its key, with the name of the part of it that is read by itself: the rows of one are not those of the whole sheet. */
const keyOf = (s: SheetDiff, axis: Axis): string => `${s.old.key}${axis === "rows" ? (s.part?.name ?? "") : ""}`;

export const itemOf = {
  /** A cell; those of a row that is new, or gone, in a block of columns whose rows went by themselves have one name together. */
  cell: (s: SheetDiff, c: CellDiff): string => {
    const isNew = c.old === undefined;
    const own = isNew === (c.now === undefined) ? undefined : s.strips.find((x) => (isNew ? isWithin(x.now, c.is.col) && x.rows.from(c.is.row) === null : isWithin(x.old, c.was.col) && x.rows.to(c.was.row) === null));
    return own === undefined ? `cell ${s.old.key} ${c.was.row},${c.was.col} ${c.is.row},${c.is.col}` : `${isNew ? "added" : "removed"} strip ${s.old.key} ${own.old.left} ${isNew ? c.is.row : c.was.row}`;
  },
  /** A filled line of the newer sheet that is new. */
  added: (s: SheetDiff, axis: Axis, n: number): string => `added ${axis} ${keyOf(s, axis)} ${n}`,
  /** A filled line of the older sheet that is gone. */
  removed: (s: SheetDiff, axis: Axis, n: number): string => `removed ${axis} ${keyOf(s, axis)} ${n}`,
  /** One cell of a line that is new or gone, where each is told by itself. */
  within: (line: string, n: number): string => `${line} ${n}`,
  order: (s: SheetDiff, axis: Axis, r: Reordered): string => `order ${axis} ${keyOf(s, axis)} ${r.first}`,
  /** The order of a block of columns whose rows went by themselves. */
  strip: (s: SheetDiff, x: Strip): string => `order strip ${s.old.key} ${x.old.left}`,
  sheetAdded: (s: SheetModel): string => `sheet added ${s.key}`,
  sheetRemoved: (s: SheetModel): string => `sheet removed ${s.key}`,
  /** What stands beside a sheet's cells, by its kind and its place among those of the kind in ThingsDiff. */
  thing: (s: SheetDiff, kind: string, k: number): string => `${kind} ${s.old.key} ${k}`,
  name: (k: number): string => `name ${k}`,
  pivot: (k: number): string => `pivot ${k}`,
  /** A sheet's own line: its name, whether it is hidden, its panes, the way its pages lie. */
  sheet: (s: SheetDiff): string => `sheet ${s.old.key}`,
  /** The sheet the file opens on. */
  opens: "opens",
} as const;
