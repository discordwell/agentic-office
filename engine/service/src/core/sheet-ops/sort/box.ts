// The cells a sort moves, and what keeps their rows from being sorted, with what to write in its place.
import type { RefusalReason } from "@agentic-office/contracts";
import { columnLetters, formatA1, type SortRows } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../sml/index.ts";
import { writableSheet } from "../context.ts";

export interface Box {
  readonly sheet: SheetModel;
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
  /** Each row from `top` to `bottom`. */
  readonly rows: readonly number[];
}
export interface Stop {
  readonly problem: string;
  readonly expected: string;
}

export const stopped = (s: Stop): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: "rows", ...s, didYouMean: null }],
});

export function cellsIn(box: Box): CellModel[] {
  return box.rows.flatMap((row) =>
    box.sheet.cells.row(row).filter((c) => c.at.col >= box.left && c.at.col <= box.right),
  );
}

export const a1 = (at: { readonly row: number; readonly col: number }): string =>
  `${columnLetters(at.col)}${at.row}`;

/** "sort rows 5 to 8 by B descending", the sort asked for with other rows. */
export function sortLine(op: SortRows, top: number, bottom: number): string {
  const by = op.by.map((k) => `${columnLetters(k.col)}${k.descending ? " descending" : ""}`);
  return `\`sort rows ${top} to ${bottom} by ${by.join(", then ")}\``;
}

/** The runs of two rows and more that none of the rows `out` is in, each as a sort of its own. */
function apart(op: SortRows, box: Box, out: ReadonlySet<number>): string {
  const runs: [number, number][] = [];
  for (const row of box.rows) {
    if (out.has(row)) continue;
    const last = runs.at(-1);
    if (last?.[1] === row - 1) last[1] = row;
    else runs.push([row, row]);
  }
  return runs
    .filter(([a, b]) => b > a)
    .slice(0, 3)
    .map(([a, b]) => sortLine(op, a, b))
    .join(" and ");
}

const listed = (rows: readonly number[]): string =>
  `row${rows.length === 1 ? "" : "s"} ${rows.slice(0, 6).join(", ")}${rows.length > 6 ? ` and ${rows.length - 6} more` : ""}`;

/** Merges a sort would pull apart: any but those that lie within one row and are the same in every row. */
function mergeStop(op: SortRows, box: Box): Stop | null {
  const met = box.sheet.merges.filter(
    (m) => m.top <= box.bottom && m.bottom >= box.top && m.left <= box.right && m.right >= box.left,
  );
  if (met.length === 0) return null;
  const spans = Map.groupBy(met, (m) => `${m.left}:${m.right}`);
  const alike = [...spans.values()].every(
    (ms) => ms.length === box.rows.length && ms.every((m) => m.top === m.bottom && m.left >= box.left && m.right <= box.right),
  );
  if (alike) return null;
  const down = met.filter((m) => m.bottom > m.top);
  const named = (down.length > 0 ? down : met).map((m) => formatA1(m, null));
  const [one, many] = [named.length === 1, named.length > 4 ? ` and ${named.length - 4} more` : ""];
  const problem = `${named.slice(0, 4).join(", ")}${many} ${one ? "is" : "are"} merged, and a merge cannot go with one row`;
  const cols = [...new Set(down.map((m) => columnLetters(m.left)))].join(", ");
  if (down.length > 0)
    return {
      problem,
      expected: `give every row under ${one ? "it" : "them"} its own value in column ${cols} on its row line, which undoes the merge${one ? "" : "s"}, and save with the sort line`,
    };
  const rest = apart(op, box, new Set(met.map((m) => m.top)));
  return { problem, expected: `sort the rows beside it by themselves${rest === "" ? "" : `: ${rest}`}` };
}

function hiddenStop(op: SortRows, box: Box): Stop | null {
  const hidden = box.rows.filter((r) => box.sheet.rows.get(r)?.hidden === true);
  if (hidden.length === 0) return null;
  const rest = apart(op, box, new Set(hidden));
  const filter = box.sheet.autoFilter !== null || box.sheet.tables.length > 0 ? " or clear the filter" : "";
  return {
    problem: `${listed(hidden)} ${hidden.length === 1 ? "is" : "are"} hidden, and a sort would move rows nobody sees`,
    expected: `show them${filter} in Excel first${rest === "" ? "" : `, or sort the rows in view by themselves: ${rest}`}`,
  };
}

/** Rows grouped under one another, whose groups a sort would mix. */
function groupStop(op: SortRows, box: Box): Stop | null {
  const level = (r: number): number => box.sheet.rows.get(r)?.outline ?? 0;
  const base = Math.min(...box.rows.map(level));
  const inner = box.rows.filter((r) => level(r) > base);
  if (inner.length === 0) return null;
  const rest = apart(op, box, new Set(box.rows.filter((r) => level(r) === base)));
  return {
    problem: `${listed(inner)} ${inner.length === 1 ? "is" : "are"} grouped under the others, and a sort would mix the groups`,
    expected: rest === "" ? "sort a list with no groups in it" : `sort each group by itself: ${rest}`,
  };
}

const HELD: Readonly<Record<string, string>> = {
  spill_anchor: "one formula fills several of its cells",
  array_master: "one array formula fills several of its cells",
  spill_member: "one formula fills several of its cells",
  array_member: "one array formula fills several of its cells",
  data_table_member: "a data table fills it",
  pivot_cell: "a PivotTable fills it",
};

function heldStop(box: Box): Stop | null {
  const c = cellsIn(box).find((x) => x.role !== "own" || x.formula?.storage === "data_table");
  if (c === undefined) return null;
  const pivot = c.role === "pivot_cell";
  return {
    problem: `${a1(c.at)} cannot move, as ${HELD[c.role] ?? "a data table fills it"}`,
    expected: pivot ? "sort the rows the PivotTable reads" : "give each row a formula of its own first",
  };
}

/** A table is sorted within its own rows and columns, or not at all. */
function tableStop(op: SortRows, box: Box): Stop | null {
  for (const t of box.sheet.tables) {
    const r = t.range;
    if (r.top > box.bottom || r.bottom < box.top || r.left > box.right || r.right < box.left) continue;
    const [first, last] = [r.top + (t.header ? 1 : 0), r.bottom - (t.totals ? 1 : 0)];
    if (box.top >= first && box.bottom <= last && box.left === r.left && box.right === r.right) continue;
    return {
      problem: `the rows run past table ${t.name}, whose own are ${first} to ${last}`,
      expected: `sort the table's: ${sortLine(op, first, last)}`,
    };
  }
  return null;
}

/** The cells a sort moves, or why it moves none. */
export function boxOf(model: WorkbookModel, op: SortRows): Box | RefusalReason {
  const sheet = writableSheet(model, op.sheet);
  if ("code" in sheet) return sheet;
  const [[top, bottom], [left, right]] = [op.rows, op.cols];
  const rows = Array.from({ length: Math.max(0, bottom - top + 1) }, (_, k) => top + k);
  const box = { sheet, top, bottom, left, right, rows };
  const outside = op.by.find((k) => k.col < left || k.col > right);
  const stop =
    outside !== undefined
      ? { problem: `column ${columnLetters(outside.col)} is not one of the rows' own`, expected: `a column from ${columnLetters(left)} to ${columnLetters(right)}` }
      : (tableStop(op, box) ?? mergeStop(op, box) ?? hiddenStop(op, box) ?? groupStop(op, box) ?? heldStop(box));
  return stop === null ? box : stopped(stop);
}
