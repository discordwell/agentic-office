// The guards of insert and delete that read the draft before any holder runs: the sheet can be written, the op's
// shape, the sheet's limits after an insert, a delete's expect against each line's label or header, and no legacy
// array, spill or data table cut by the line. The holders and keptGuard give the rest: kept_part_refers,
// formula_unparsed, three_d_reference and would_break_references.
import { most } from "../extent.ts";
import type { RefusalReason, ShownCell } from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { formatA1, MAX_COLS, MAX_ROWS, type CellAt } from "@agentic-office/types";
import { regionAt, rowLabel } from "../regions/find-hits.ts";
import { isFilled } from "../regions/grid.ts";
import { shownText } from "../regions/shown.ts";
import { formulasOfKind, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { shownAt, writableSheet } from "../sheet-ops/context.ts";
import { splitArray } from "./refusals.ts";
import { crosses } from "./span.ts";
import type { HolderChange } from "./types.ts";

const MAX_INSERT = 1_000;

export const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** The sheet a line op names, writable; or its refusal. */
export function lineSheet(model: WorkbookModel, c: HolderChange): SheetModel | RefusalReason {
  return writableSheet(model, c.sheet);
}

/** An insert's count and place, and the sheet's limits once the lines are in. `whole`: a whole save's puts in any number. */
export function insertProblem(sheet: SheetModel, c: HolderChange, whole: boolean): RefusalReason | null {
  const max = c.axis === "row" ? MAX_ROWS : MAX_COLS;
  if (!Number.isInteger(c.delta) || c.delta < 1 || c.delta > (whole ? max : MAX_INSERT))
    return invalid(
      `ops[${c.index}].count`,
      `${c.delta} ${c.axis === "row" ? "rows" : "columns"} in one insert`,
      `one takes 1 to ${whole ? max : MAX_INSERT}`,
    );
  if (!Number.isInteger(c.at) || c.at < 1 || c.at > max)
    return invalid(`ops[${c.index}].before`, `line ${c.at}`, `1 to ${max}`);
  const rows = sheet.cells.rowNumbers();
  const last =
    c.axis === "row"
      ? most(sheet.rows.keys(), rows.at(-1) ?? 0)
      : most(rows.map((r) => sheet.cells.row(r).at(-1)?.at.col ?? 0), 0);
  if (last >= c.at && last + c.delta > max)
    return { code: "limit_exceeded", limit: "sheet_size", max, got: last + c.delta };
  return null;
}

const fold = (s: string): string => foldLookalikes(s.trim()).folded;

/** What a deleted line reads as: a row's label, a column's header, or its first text. */
export function lineLabel(
  model: WorkbookModel,
  sheet: SheetModel,
  axis: "row" | "col",
  n: number,
): string {
  if (axis === "row")
    return rowLabel(sheet, regionAt(sheet, model, n, firstCol(sheet, n)), n) ?? "";
  for (const r of sheet.cells.rowNumbers()) {
    const c = sheet.cells.get(r, n);
    if (c === undefined || !isFilled(c)) continue;
    const region = regionAt(sheet, model, r, n);
    const header = region?.columns.find((p) => p.col === n)?.header;
    return header ?? shownText(c, model).shown;
  }
  return "";
}

function firstCol(sheet: SheetModel, row: number): number {
  return sheet.cells.row(row).find((c) => isFilled(c))?.at.col ?? 1;
}

/** A delete's expect: one label per row or one header per column, each equal after folding. */
export function deleteExpectProblem(
  model: WorkbookModel,
  sheet: SheetModel,
  c: HolderChange,
  expect: readonly string[],
): RefusalReason | null {
  const n = -c.delta;
  if (expect.length !== n)
    return invalid(
      `ops[${c.index}].expect`,
      `${expect.length} labels for ${n} lines`,
      "one label per line",
    );
  for (let i = 0; i < n; i++) {
    const line = c.at + i;
    const label = lineLabel(model, sheet, c.axis, line);
    const sent = expect[i] ?? "";
    if (fold(label) === fold(sent)) continue;
    const at: CellAt =
      c.axis === "row"
        ? { sheet: sheet.key, row: line, col: firstCol(sheet, line) }
        : { sheet: sheet.key, row: 1, col: line };
    const now: ShownCell = shownAt(model, sheet, at);
    return {
      code: "expected_value_mismatch",
      at:
        c.axis === "row"
          ? formatA1({ top: line, left: 1, bottom: line, right: MAX_COLS }, sheet.name)
          : formatA1({ top: 1, left: line, bottom: MAX_ROWS, right: line }, sheet.name),
      expect: sent,
      now,
      label: c.axis === "row" ? label : null,
      header: c.axis === "col" ? label : null,
      holders: holders(model, sheet, c, sent),
    };
  }
  return null;
}

/** Lines near the delete whose label is the one sent: the agent may have counted wrong. */
function holders(
  model: WorkbookModel,
  sheet: SheetModel,
  c: HolderChange,
  sent: string,
): { at: string; label: string | null }[] {
  const out: { at: string; label: string | null }[] = [];
  if (fold(sent) === "") return out;
  const lines = c.axis === "row" ? sheet.cells.rowNumbers() : columnsOf(sheet);
  for (const n of lines) {
    if (out.length >= 10) break;
    if (fold(lineLabel(model, sheet, c.axis, n)) !== fold(sent)) continue;
    const at =
      c.axis === "row"
        ? `${n}:${n}`
        : formatA1({ top: 1, left: n, bottom: MAX_ROWS, right: n }, null);
    out.push({ at, label: sent });
  }
  return out;
}

function columnsOf(sheet: SheetModel): number[] {
  const cols = new Set<number>();
  for (const r of sheet.cells.rowNumbers()) for (const c of sheet.cells.row(r)) cols.add(c.at.col);
  return [...cols].sort((a, b) => a - b);
}

/** A legacy array, a spill or a data table the line cuts. */
export function splitProblem(sheet: SheetModel, c: HolderChange): RefusalReason | null {
  for (const p of sheet.cells.parts)
    for (const cell of [...formulasOfKind(p, "array"), ...formulasOfKind(p, "dataTable")].sort((a, b) => a.at.row - b.at.row || a.at.col - b.at.col)) {
      const f = cell.formula;
      const area = f?.spill ?? f?.dataTable?.ref ?? null;
      if (area === null || (area.top === area.bottom && area.left === area.right)) continue;
      if (crosses(area, c)) return splitArray(c, formatA1(area, sheet.name));
    }
  return null;
}
