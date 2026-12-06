// What a workbook claim's `now` means: a claim true in meaning is accepted. A value or formula a cell holds, as shown
// or stored; a row's values joined, or a phrase that names its label; "(empty)" for a cleared cell; and a cell the turn
// changed only as a consequence, rewritten, grown or recalculated. A value no cell holds, and a cell the turn did not
// touch, still fail.
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { cellMatches, type Scalar } from "../../core/sheet-ops/expect.ts";
import type { CellModel } from "../../core/sml/index.ts";
import { inBase } from "./turn.ts";
import type { SheetView } from "./types.ts";

const folded = (s: string): string => foldLookalikes(s.trim()).folded.toLowerCase();
/** The cells of an area a claim is read in, at most. */
const ROWS = 1_000;
const COLS = 100;
/** Runs of unchecked cells a claim's note names before it counts the rest. */
const RUNS = 6;
/** How a claim joins a row's values: " | ", " · ", " / ", "; " or ", ". */
export const JOINS: RegExp = /\s+[|·/]\s+|;\s+|,\s+/u;

/** "(empty)", "empty", "blank" and "" all say a cell holds nothing now. */
export const cleared = (now: string): boolean =>
  /^\(?\s*(?:empty|blank|cleared|nothing)?\s*\)?$/iu.test(now.trim());

/**
 * Whether a claimed `now` is what a cell of the area holds: its value as shown or stored, or its formula. The text is
 * compared as sent first, so a code typed as text, "00123", matches itself and not only the number 123.
 */
export function holds(view: SheetView, a: RangeAt, now: string): boolean {
  const sheet = view.state.model.sheets.find((s) => s.key === a.sheet);
  if (sheet === undefined) return false;
  for (let row = a.top; row <= Math.min(a.bottom, a.top + ROWS - 1); row++)
    for (let col = a.left; col <= Math.min(a.right, a.left + COLS - 1); col++)
      if (cellHolds(view, sheet.cells.get(row, col), now)) return true;
  return false;
}

function cellHolds(view: SheetView, c: CellModel | undefined, now: string): boolean {
  const num: Scalar = now.trim() !== "" && Number.isFinite(Number(now)) ? Number(now) : null;
  const ctx = { model: view.state.model, group: null };
  if (cellMatches(c, now, ctx) || (num !== null && cellMatches(c, num, ctx))) return true;
  return (
    c !== undefined &&
    num === null &&
    c.input.kind === "text" &&
    folded(c.input.s).includes(folded(now))
  );
}

/** Whether a claim names a cell: the cell holds one of its values, or its text is a label the claim contains. */
function named(view: SheetView, c: CellModel | undefined, now: string, parts: readonly string[]) {
  const label = c?.input.kind === "text" && c.input.s.trim() !== "" ? folded(c.input.s) : null;
  return (
    (label !== null && folded(now).includes(label)) || parts.some((p) => cellHolds(view, c, p))
  );
}

/** Cells as runs: down the column for a one-column area, else along each row. */
function runsOf(cells: readonly CellAt[], down: boolean): RangeAt[] {
  const runs: RangeAt[] = [];
  for (const { sheet, row, col } of cells) {
    const last = runs.at(-1);
    const joins =
      last !== undefined &&
      (down ? last.bottom === row - 1 : last.top === row && last.right === col - 1);
    if (last !== undefined && joins)
      runs[runs.length - 1] = down ? { ...last, bottom: row } : { ...last, right: col };
    else runs.push({ sheet, top: row, bottom: row, left: col, right: col });
  }
  return runs;
}

/**
 * The cells of a claimed range that the claim does not name, as runs such as "Calc!B7:F7": what an accepted claim did
 * not check. Null for one cell, or when each cell is named. Read within the sheet's used range.
 */
export function unchecked(view: SheetView, a: RangeAt, now: string): string | null {
  const sheet = view.state.model.sheets.find((s) => s.key === a.sheet);
  if (sheet === undefined || sheet.used === null) return null;
  const used = sheet.used;
  const top = Math.max(a.top, used.top);
  const bottom = Math.min(a.bottom, used.bottom, top + ROWS - 1);
  const left = Math.max(a.left, used.left);
  const right = Math.min(a.right, used.right, left + COLS - 1);
  if (top >= bottom && left >= right) return null;
  const parts = [now, ...now.split(JOINS)].filter((p) => p.trim() !== "");
  const cells: CellAt[] = [];
  for (let row = top; row <= bottom; row++)
    for (let col = left; col <= right; col++)
      if (!named(view, sheet.cells.get(row, col), now, parts))
        cells.push({ sheet: a.sheet, row, col });
  const runs = runsOf(cells, left === right);
  if (runs.length === 0) return null;
  const shown = runs.slice(0, RUNS).map((r) => formatA1(r, sheet.name));
  return runs.length > RUNS
    ? `${shown.join(", ")} and ${runs.length - RUNS} more`
    : shown.join(", ");
}

/** A `now` the area holds, whole or as its joined parts, each held; or one that names a line's label. */
export function meant(
  view: SheetView,
  a: RangeAt,
  now: string,
  labels: readonly string[],
): boolean {
  if (holds(view, a, now)) return true;
  if (labels.some((l) => l.trim() !== "" && folded(now).includes(folded(l)))) return true;
  const parts = now.split(JOINS).filter((p) => p.trim() !== "");
  return parts.length > 1 && parts.every((p) => holds(view, a, p));
}

const same = (x: CellModel | undefined, y: CellModel | undefined): boolean =>
  JSON.stringify([x?.input ?? null, x?.cached ?? null]) ===
  JSON.stringify([y?.input ?? null, y?.cached ?? null]);

/** Whether a cell of the area differs from the base: written, rewritten, grown, recalculated, inserted or emptied. */
export function touched(view: SheetView, a: RangeAt): boolean {
  const now = view.state.model.sheets.find((s) => s.key === a.sheet);
  if (now === undefined) return false;
  for (let row = a.top; row <= Math.min(a.bottom, a.top + ROWS - 1); row++)
    for (let col = a.left; col <= Math.min(a.right, a.left + COLS - 1); col++) {
      const at = { sheet: a.sheet, row, col };
      const was = inBase(view, at);
      const c = now.cells.get(row, col);
      if (was === null) {
        if (c !== undefined) return true;
        continue;
      }
      const old = view.base.model.sheets.find((s) => s.key === was.sheet);
      if (!same(c, old?.cells.get(was.row, was.col))) return true;
    }
  return false;
}
