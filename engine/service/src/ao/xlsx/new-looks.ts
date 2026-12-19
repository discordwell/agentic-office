// A look line new in format.md, in a save whose sheet file inserts rows or columns, names lines as the folder laid them
// out, as every line the folder shows does: its look goes before the inserts, so it grows with the lines inserted
// inside its range, each taking the look of the line before it. Only along an axis where a range can name no line the
// folder shows does it mean lines as the save leaves the sheet: rows or columns wholly inside the lines the inserts
// add, by their new numbers or letters, as the guide says to write an inserted line, or wholly past the sheet's last
// line. Each axis is read so on its own, and such a look goes once the inserts are made.
import { wholeAxis } from "../../core/sheet-ops/format-lines.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { mapped } from "./changed.ts";
import { newLine, type SheetEdit } from "./edits.ts";
import { reachOf, type Reach } from "./format-calls.ts";

type Axis = "rows" | "cols";

const movesOf = (edits: readonly SheetEdit[], sheet: string): SheetEdit[] =>
  edits.filter((m) => (m.kind === "insert" || m.kind === "delete") && m.sheet === sheet);

/** The lines, first and last, each insert of `axis` adds, as the save's moves leave the sheet. */
function added(moves: readonly SheetEdit[], axis: Axis): [number, number][] {
  return moves.flatMap((m): [number, number][] => {
    if (m.kind !== "insert" || m.axis !== axis) return [];
    const at = mapped(m.after, axis, moves);
    return at === null ? [] : [[at + 1, at + m.count]];
  });
}

/** Whether every line from `a` to `z` is one the spans hold. */
function within(spans: readonly [number, number][], a: number, z: number): boolean {
  let next = a;
  for (const [first, last] of spans.toSorted(([x], [y]) => x - y))
    if (first <= next && next <= last) next = last + 1;
  return next > z;
}

/** The axis along which a range names only lines the save's inserts add, by their new numbers or letters. */
function inserted(r: Area, moves: readonly SheetEdit[]): Axis | null {
  if (within(added(moves, "rows"), r.top, r.bottom)) return "rows";
  return within(added(moves, "cols"), r.left, r.right) ? "cols" : null;
}

/** For each axis, whether a range names its lines as the save leaves the sheet. */
type Late = Readonly<Record<Axis, boolean>>;

const NOT_LATE: Late = { rows: false, cols: false };

/**
 * Each axis on its own: late when the range names only lines the save's inserts add along it, or lines wholly past the
 * sheet's last along an axis the save inserts lines on.
 */
function lateAxes(r: Area, moves: readonly SheetEdit[], reach: Reach): Late {
  const [rows, cols] = [added(moves, "rows"), added(moves, "cols")];
  return {
    rows: within(rows, r.top, r.bottom) || (rows.length > 0 && r.top > reach.bottom),
    cols: within(cols, r.left, r.right) || (cols.length > 0 && r.left > reach.right),
  };
}

/** A look line format.md adds: a range given a look, not columns given a width. */
const newLook = (e: SheetEdit): e is Extract<SheetEdit, { kind: "look" }> =>
  e.kind === "look" &&
  e.from.file === "format.md" &&
  e.from.before === "" &&
  e.from.after !== "" &&
  e.target.width === undefined;

/**
 * The save's edits, each new look line whose range can name no line the folder shows along an axis marked to go after
 * the inserts: one wholly inside the lines they add, or wholly past the sheet's last row or column with the save's own
 * cells and fills in, along an axis the save inserts lines on. Its range then names lines as the save leaves the
 * sheet: those of a late axis as written, those of the other as the folder laid them out, grown by the lines inserted
 * inside them, so a new column over the data rows reaches a row inserted among them.
 */
export function lateLooks(edits: readonly SheetEdit[], model: WorkbookModel): SheetEdit[] {
  return edits.map((e) => {
    if (!newLook(e)) return e;
    const p = parseA1(e.target.range);
    if (!p.ok) return e;
    const moves = movesOf(edits, e.sheet);
    const own = edits.filter((x) => x.kind !== "tab" && x.sheet === e.sheet && !newLine(x));
    const late = lateAxes(p.range, moves, reachOf(model, e.sheet, own, false));
    if (!late.rows && !late.cols) return e;
    const now = grown(p.range, moves, late);
    return now === null
      ? { ...e, late: true }
      : { ...e, late: true, target: { ...e.target, range: formatA1(now, null) } };
  });
}

/** Line `n` of the folder as the save's moves leave it, less the lines its deletes take up to line `upTo`. */
function shifted(n: number, upTo: number, axis: Axis, moves: readonly SheetEdit[]): number {
  let to = n;
  for (const m of moves) {
    if (m.kind === "insert" && m.axis === axis && m.after < n) to += m.count;
    if (m.kind === "delete" && m.axis === axis)
      to -= Math.max(0, Math.min(m.last, upTo) - m.first + 1);
  }
  return to;
}

/**
 * A range of the folder's numbers as the save's moves leave it, grown by the lines inserted inside it; null: gone.
 * Whole columns keep every row, whole rows every column, and a late axis the lines it names.
 */
function grown(r: Area, moves: readonly SheetEdit[], late = NOT_LATE): Area | null {
  const whole = wholeAxis(r);
  const [top, bottom] =
    whole === "cols" || late.rows
      ? [r.top, r.bottom]
      : [shifted(r.top, r.top - 1, "rows", moves), shifted(r.bottom, r.bottom, "rows", moves)];
  const [left, right] =
    whole === "rows" || late.cols
      ? [r.left, r.right]
      : [shifted(r.left, r.left - 1, "cols", moves), shifted(r.right, r.right, "cols", moves)];
  return bottom < top || right < left ? null : { top, left, bottom, right };
}

/**
 * Where a look the save wrote went, as the file now numbers its lines, on a sheet whose lines the save inserted or
 * deleted, so that a range read otherwise than meant shows in the receipt; "" elsewhere.
 */
export function lookPlace(e: SheetEdit, written: readonly SheetEdit[]): string {
  if (e.kind !== "look" || e.from.after === "" || e.target.width !== undefined) return "";
  const p = parseA1(e.target.range);
  const moves = movesOf(written, e.sheet);
  if (!p.ok || moves.length === 0) return "";
  const r = p.range;
  const axis = e.late === true ? inserted(r, moves) : null;
  if (axis !== null) {
    const n = axis === "rows" ? r.bottom - r.top + 1 : r.right - r.left + 1;
    return `, on ${formatA1(r, null)}, the inserted ${axis === "rows" ? "row" : "column"}${n === 1 ? "" : "s"}`;
  }
  const now = e.late === true ? r : grown(r, moves);
  return now === null
    ? ", on no cell, as the save deletes its lines"
    : `, on ${formatA1(now, null)} as the file now numbers it`;
}
