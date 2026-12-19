// A look line new in format.md, in a save whose sheet file inserts rows or columns, names lines as the folder laid them
// out, as every line the folder shows does: its look goes before the inserts, so it grows with the lines inserted
// inside its range, each taking the look of the line before it. Only a range that can name no line the folder shows
// means lines as the save leaves the sheet: one wholly inside the lines the inserts add, by their new numbers or
// letters, as the guide says to write an inserted line, or one wholly past the sheet's last line. It goes once the
// inserts are made.
import { wholeAxis } from "../../core/sheet-ops/format-lines.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { mapped } from "./changed.ts";
import { newLine, type SheetEdit } from "./edits.ts";
import { reachOf } from "./format-calls.ts";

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

/** A look line format.md adds: a range given a look, not columns given a width. */
const newLook = (e: SheetEdit): e is Extract<SheetEdit, { kind: "look" }> =>
  e.kind === "look" &&
  e.from.file === "format.md" &&
  e.from.before === "" &&
  e.from.after !== "" &&
  e.target.width === undefined;

/**
 * The save's edits, each new look line whose range can name no line the folder shows marked to go after the inserts:
 * one wholly inside the lines they add, or wholly past the sheet's last row or column with the save's own cells and
 * fills in, along an axis the save inserts lines on.
 */
export function lateLooks(edits: readonly SheetEdit[], model: WorkbookModel): SheetEdit[] {
  return edits.map((e) => {
    if (!newLook(e)) return e;
    const p = parseA1(e.target.range);
    if (!p.ok) return e;
    const moves = movesOf(edits, e.sheet);
    const own = edits.filter((x) => x.kind !== "tab" && x.sheet === e.sheet && !newLine(x));
    const reach = reachOf(model, e.sheet, own, false);
    const r = p.range;
    const past =
      (added(moves, "rows").length > 0 && r.top > reach.bottom) ||
      (added(moves, "cols").length > 0 && r.left > reach.right);
    return past || inserted(r, moves) !== null ? { ...e, late: true } : e;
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
 * Whole columns keep every row, and whole rows every column.
 */
function grown(r: Area, moves: readonly SheetEdit[]): Area | null {
  const whole = wholeAxis(r);
  const [top, bottom] =
    whole === "cols"
      ? [r.top, r.bottom]
      : [shifted(r.top, r.top - 1, "rows", moves), shifted(r.bottom, r.bottom, "rows", moves)];
  const [left, right] =
    whole === "rows"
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
