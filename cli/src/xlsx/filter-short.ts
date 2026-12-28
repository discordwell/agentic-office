// Rows a save filled just below the range a sheet's filter buttons have, and columns it filled just right of it, which
// their range leaves out: a filter sorts and hides only the rows of its range and puts buttons only on its columns,
// so the receipt names them and the line that takes them in, the one `#` line of a sheet's file a save writes. Rows
// and columns a changed range leaves out are the line's own choice and get no note, and a row that totals the ones
// above it is no row to sort among them: the line stops above it.
import { anchored, linesMoved, origin, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

type Axis = "rows" | "cols";
/** A sheet before the save and after it, and the save's inserts and deletes on it. */
interface Saved {
  readonly was: SheetModel;
  readonly now: SheetModel;
  readonly model: WorkbookModel;
  readonly moves: ReturnType<typeof linesMoved>;
}

/** Whether line `k`, a row or a column, holds something along `area`. */
function filled(sheet: SheetModel, area: Area, axis: Axis, k: number): boolean {
  const [from, to] = axis === "rows" ? [area.left, area.right] : [area.top, area.bottom];
  for (let j = from; j <= to; j++) {
    const c = axis === "rows" ? sheet.cells.get(k, j) : sheet.cells.get(j, k);
    if ((c?.input.kind ?? "empty") !== "empty") return true;
  }
  return false;
}

/** Whether row `k` of the saved sheet is a table's total row. */
const totals = (s: Saved, k: number): boolean =>
  regionsOf(s.now, s.model).some((r) => r.totalRow === k);

/**
 * The first and the last line the save filled in the run of filled lines past `edge`, up to a total; null for none.
 * A line that held something before the save, wherever an insert moved it, is not one the save filled.
 */
function filledPast(s: Saved, { had, f }: Ranges, axis: Axis, edge: number): [number, number] | null {
  let run: [number, number] | null = null;
  for (let k = edge + 1; filled(s.now, f, axis, k) && !(axis === "rows" && totals(s, k)); k++) {
    const from = origin(k, axis, s.moves);
    if (from === null || !filled(s.was, had, axis, from)) run = [run?.[0] ?? k, k];
  }
  return run;
}

/** The filter's range before the save and after it. */
interface Ranges {
  readonly had: Area;
  readonly f: Area;
}

const ONLY = "of the `#` lines, a save writes this one alone";

/**
 * The line for the rows or columns the save filled past the filter's range that its range leaves out, with the sheet's
 * file at `path`; null for none.
 */
function shortLine(path: string, s: Saved, ranges: Ranges, axis: Axis): string | null {
  const { had, f } = ranges;
  const rows = axis === "rows";
  const edge = anchored(rows ? had.bottom : had.right, axis, s.moves);
  const reach = rows ? f.bottom : f.right;
  const run = edge < (rows ? f.top : f.left) ? null : filledPast(s, ranges, axis, edge);
  if (run === null || run[1] <= reach) return null;
  const [first, last] = [Math.max(run[0], reach + 1), run[1]];
  const one = first === last;
  const name = rows ? String : columnLetters;
  const lines = `${rows ? "row" : "column"}${one ? ` ${name(last)}` : `s ${name(first)} to ${name(last)}`}`;
  const beside = `${rows ? "below" : "beside"} ${formatA1(rows ? { ...f, bottom: edge } : { ...f, right: edge }, null)}`;
  const grown = formatA1(rows ? { ...f, bottom: last } : { ...f, right: last }, null);
  return `${lines}, filled, right ${beside}, ${one ? "is" : "are"} not in the filter buttons' range ${formatA1(f, null)}: write \`# filter buttons on ${grown}\` in ${path} to take ${one ? "it" : "them"} in: ${ONLY}`;
}

/**
 * One line for each sheet whose save filled rows right below or columns right beside its filter's range that its
 * range leaves out. A sheet is found in `before` by its key, so one the save renamed is still the sheet it was.
 */
export function filterShort(
  before: WorkbookModel,
  after: WorkbookLayout,
  written: readonly SheetEdit[],
): string[] {
  const out: string[] = [];
  for (const [path, layout] of after.sheets) {
    const now = after.model.sheets.find((s) => s.name === layout.name);
    const was = before.sheets.find((s) => s.key === now?.key);
    const [had, f] = [was?.autoFilter ?? null, now?.autoFilter ?? null];
    if (now === undefined || was === undefined || had === null || f === null) continue;
    const saved: Saved = { was, now, model: after.model, moves: linesMoved(written, was.name) };
    for (const axis of ["rows", "cols"] as const) {
      const line = shortLine(path, saved, { had, f }, axis);
      if (line !== null) out.push(line);
    }
  }
  return out;
}
