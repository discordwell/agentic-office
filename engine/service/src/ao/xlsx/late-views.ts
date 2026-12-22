// A sheet's line in book.md in a save that puts in or takes out rows or columns: the cells that print, the rows repeated
// atop each page and the panes name lines as the folder laid them out, as every line does, and move with them. They are
// read as the save leaves the sheet where only that reads right: an area whose end is then the last line of its list
// and was not before, a repeated or last frozen row that is then a header, or one the save puts in, and none before.
// Such a line goes once the inserts are made, as written.
import { columnLetters, parseA1, type Area } from "@agentic-office/types";
import { isFilled, regionsOf } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { newLine, type SheetEdit } from "./edits.ts";
import { reachOf } from "./format-calls.ts";
import { linesMoved } from "./lines-moved.ts";
import { grown, writes } from "./new-looks.ts";

type View = Extract<SheetEdit, { kind: "view" }>;
type Axis = "rows" | "cols";
interface On {
  readonly s: SheetModel;
  readonly model: WorkbookModel;
  /** The sheet's own edits, and those of them that put in or take out lines. */
  readonly own: readonly SheetEdit[];
  readonly moves: readonly SheetEdit[];
}

const line = (axis: Axis, n: number): Area =>
  axis === "rows" ? { top: n, bottom: n, left: 1, right: 1 } : { top: 1, bottom: 1, left: n, right: n };

/** Where the save leaves a line of the folder; null where it takes it out. */
function placeOf({ moves }: On, axis: Axis, n: number): number | null {
  const now = grown(line(axis, n), moves);
  return now === null ? null : axis === "rows" ? now.top : now.left;
}

/** Whether a cell of the area holds something on line `n` as laid out, or the save writes one there. */
function holds({ s, own }: On, axis: Axis, a: Area, n: number): boolean {
  if (axis === "rows") return s.cells.row(n).some((c) => c.at.col >= a.left && c.at.col <= a.right && isFilled(c)) || writes(own, n, { ...a, bottom: n });
  const rows = s.cells.rowNumbers().filter((r) => r >= a.top && r <= a.bottom);
  return rows.some((r) => isFilled(s.cells.get(r, n))) || writes(own, a.top, { ...a, left: n, right: n });
}

/** Lines the save puts in right after line `n` as laid out. */
const after = ({ moves }: On, axis: Axis, n: number): number =>
  moves.reduce((k, m) => (m.kind === "insert" && m.axis === axis && m.after === n ? k + m.count : k), 0);

/** Whether an area's end is the last line of its list as the save leaves the sheet, and was not as laid out. */
function endsNow(on: On, a: Area, axis: Axis): boolean {
  if (!on.moves.some((m) => (m.kind === "insert" || m.kind === "delete") && m.axis === axis)) return false;
  const [first, end] = axis === "rows" ? [a.top, a.bottom] : [a.left, a.right];
  const last = (n: number): boolean => holds(on, axis, a, n) && !holds(on, axis, a, n + 1);
  if (last(end)) return false;
  const taken = on.moves.reduce((k, m) => (m.kind === "delete" && m.axis === axis ? k + m.last - m.first + 1 : k), 0);
  const reach = reachOf(on.model, on.s.name, on.own, false);
  let n = Math.min(end + taken, axis === "rows" ? reach.bottom : reach.right);
  while (n >= first && !last(n)) n--;
  const now = n < first ? null : placeOf(on, axis, n);
  return now !== null && (now === end || now + after(on, axis, n) === end);
}

/** Whether row `n` names a header, or a row the save puts in, as the save leaves the sheet, and no header as laid out. */
function headsNow(on: On, n: number): boolean {
  const heads = regionsOf(on.s, on.model).flatMap((r) => (r.headerRow === null ? [] : [r.headerRow]));
  if (heads.includes(n) || !on.moves.some((m) => m.kind !== "tab" && "axis" in m && m.axis === "rows")) return false;
  if (heads.some((h) => placeOf(on, "rows", h) === n)) return true;
  const laid = Array.from({ length: n }, (_, k) => placeOf(on, "rows", k + 1));
  return !laid.includes(n) && !on.moves.some((m) => m.kind === "delete");
}

const areasOf = (text: string | null | undefined): Area[] =>
  (text ?? "").split(", ").flatMap((p) => {
    const at = parseA1(p);
    return at.ok ? [at.range] : [];
  });

const lastOf = (rows: string | null | undefined): number | null => (rows == null ? null : Number(rows.split(":").at(-1)));

/** The view as one edit for each way its lines are read: what is late goes after the inserts. */
function parted(e: View, on: On): View[] {
  const { repeatRows, repeatCols, ...rest } = e.print ?? {};
  const heads = (n: number | null): boolean => n !== null && n > 0 && headsNow(on, n);
  const parts: { readonly late: boolean; readonly freeze: View["freeze"]; readonly print: NonNullable<View["print"]> }[] = [
    { late: heads(e.freeze?.rows ?? null), freeze: e.freeze, print: {} },
    { late: heads(lastOf(repeatRows)), freeze: null, print: { ...(repeatRows === undefined ? {} : { repeatRows }), ...(repeatCols === undefined ? {} : { repeatCols }) } },
    { late: areasOf(rest.page?.area).some((a) => endsNow(on, a, "rows") || endsNow(on, a, "cols")), freeze: null, print: rest },
  ];
  return [false, true].flatMap((late): View[] => {
    const its = parts.filter((p) => p.late === late);
    const freeze = its.find((p) => p.freeze !== null)?.freeze ?? null;
    const print = Object.assign({}, ...its.map((p) => p.print)) as NonNullable<View["print"]>;
    const asks = Object.keys(print).length > 0;
    return freeze === null && !asks ? [] : [{ ...e, freeze, print: asks ? print : null, ...(late ? { late } : {}) }];
  });
}

/** The save's edits, each view's lines that are named as the save leaves its sheet marked to go after the inserts. */
export function lateViews(edits: readonly SheetEdit[], model: WorkbookModel): SheetEdit[] {
  return edits.flatMap((e) => {
    const moves = e.kind === "view" ? linesMoved(edits, e.sheet) : [];
    const s = e.kind === "view" ? model.sheets.find((x) => x.name === e.sheet) : undefined;
    if (e.kind !== "view" || s === undefined || moves.length === 0) return e;
    const own = edits.filter((x) => x.kind !== "tab" && x.sheet === e.sheet && !newLine(x));
    return parted(e, { s, model, own, moves });
  });
}

/** Where the lines a view names went, on a sheet whose lines the save moved, as the file now numbers them; "" as written. */
export function viewPlace(e: SheetEdit, now: WorkbookModel, written: readonly SheetEdit[], named: (sheet: string) => string): string {
  const s = e.kind === "view" && linesMoved(written, e.sheet).length > 0 ? now.sheets.find((x) => x.name === named(e.sheet)) : undefined;
  if (e.kind !== "view" || s === undefined) return "";
  const { area } = s.print.page;
  const rows = s.print.titleRows;
  const asked = e.print?.page?.area;
  const last = lastOf(e.print?.repeatRows);
  const words = [
    ...(asked == null || area === null || area === asked ? [] : [`prints only ${area}`]),
    ...(last === null || rows === null || rows.last === last ? [] : [`prints ${rows.first === rows.last ? `row ${rows.last}` : `rows ${rows.first} to ${rows.last}`} atop each page`]),
    ...(e.freeze === null || s.frozen === null || (s.frozen.rows === e.freeze.rows && s.frozen.cols === e.freeze.columns)
      ? []
      : [`frozen at ${columnLetters(s.frozen.cols + 1)}${s.frozen.rows + 1}`]),
  ];
  return words.length === 0 ? "" : `, as the file now numbers it: ${words.join(" · ")}`;
}
