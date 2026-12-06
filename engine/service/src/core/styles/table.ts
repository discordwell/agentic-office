// Which of a table style's conditional formats a cell takes (ECMA-376 Part 1 17.7.6): those w:tblLook turns on for the
// table, for a cell in the first or last row or column, by its position or, where a row or cell carries w:cnfStyle, by
// the flags that names.
import { attr, child, type Named } from "../wml/names.ts";
import type { Condition } from "./resolve.ts";

export type ConditionFlags = Readonly<Record<Condition, boolean>>;

const NONE: ConditionFlags = { firstRow: false, lastRow: false, firstCol: false, lastCol: false };

// tblLook's w:val bit mask as the first edition writes it: 0x0020 first row, 0x0040 last row, 0x0080 first column,
// 0x0100 last column. A later edition writes the attributes, which win where both are present.
const LOOK_BITS: Readonly<Record<Condition, number>> = {
  firstRow: 0x0020,
  lastRow: 0x0040,
  firstCol: 0x0080,
  lastCol: 0x0100,
};
const LOOK_ATTRS: Readonly<Record<Condition, string>> = {
  firstRow: "firstRow",
  lastRow: "lastRow",
  firstCol: "firstColumn",
  lastCol: "lastColumn",
};
// cnfStyle's w:val is twelve binary digits, the first four these flags in this order.
const CNF_ORDER: readonly Condition[] = ["firstRow", "lastRow", "firstCol", "lastCol"];

function onOff(v: string | undefined): boolean | undefined {
  if (v === undefined) return undefined;
  return !(v === "0" || v === "false" || v === "off");
}

/** The table's w:tblLook in its w:tblPr; every condition off when it is absent (inference: nothing turns them on). */
export function tableLook(n: Named, tblPr: number): ConditionFlags {
  const look = tblPr < 0 ? -1 : child(n, tblPr, "w:tblLook");
  if (look < 0) return NONE;
  const mask = Number.parseInt(attr(n, look, "w", "val") ?? "0", 16) || 0;
  const flag = (c: Condition): boolean =>
    onOff(attr(n, look, "w", LOOK_ATTRS[c])) ?? (mask & LOOK_BITS[c]) !== 0;
  return {
    firstRow: flag("firstRow"),
    lastRow: flag("lastRow"),
    firstCol: flag("firstCol"),
    lastCol: flag("lastCol"),
  };
}

/** The w:cnfStyle of a w:trPr or w:tcPr, or null when it has none. */
export function cnfFlags(n: Named, pr: number): ConditionFlags | null {
  const cnf = pr < 0 ? -1 : child(n, pr, "w:cnfStyle");
  if (cnf < 0) return null;
  const val = attr(n, cnf, "w", "val") ?? "";
  const flag = (c: Condition): boolean =>
    onOff(attr(n, cnf, "w", LOOK_ATTRS[c])) ?? val.charAt(CNF_ORDER.indexOf(c)) === "1";
  return {
    firstRow: flag("firstRow"),
    lastRow: flag("lastRow"),
    firstCol: flag("firstCol"),
    lastCol: flag("lastCol"),
  };
}

/** Where a cell sits: its row of rows and its column of the row's cells, from 0. */
export interface CellAt {
  readonly row: number;
  readonly rows: number;
  readonly col: number;
  readonly cols: number;
}

/** The conditions on for a cell: the look turns each on, and the cell's or row's cnfStyle, else its position, places it. */
export function cellConditions(
  look: ConditionFlags,
  at: CellAt,
  row: ConditionFlags | null,
  cell: ConditionFlags | null,
): Condition[] {
  const placed: ConditionFlags = {
    firstRow: (cell ?? row)?.firstRow ?? at.row === 0,
    lastRow: (cell ?? row)?.lastRow ?? at.row === at.rows - 1,
    firstCol: cell?.firstCol ?? at.col === 0,
    lastCol: cell?.lastCol ?? at.col === at.cols - 1,
  };
  return CNF_ORDER.filter((c) => look[c] && placed[c]);
}
