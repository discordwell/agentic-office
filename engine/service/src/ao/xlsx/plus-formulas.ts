// A formula typed on a `+ |` line is in the folder's numbers, as a cell line under an insert line is: a number of the
// run's own rows names that new row (the row line above is `after`, so its first is `after + 1`), and every other
// reference names a row as the folder shows it. The insert writes a run's values once the save's inserts and deletes
// are made, so each formula goes in the numbers they leave. One that names a row the save deletes leaves its run
// unwritten, as a value no cell takes does.
import type { WorkbookModel } from "../../core/sml/index.ts";
import { parseA1, type ValueInput } from "@agentic-office/types";
import { anchored } from "./changed.ts";
import type { Problem, SheetEdit } from "./edits.ts";
import { newLineFormula, type NewCell } from "./new-formula.ts";
import { cellKey } from "./sheet.ts";

type Insert = Extract<SheetEdit, { kind: "insert" }>;

/** The column number of a values key, "D". */
const colOf = (key: string): number => {
  const p = parseA1(`${key}1`);
  return p.ok ? p.range.left : 0;
};

/**
 * The save's edits with each `+ |` run's formulas in the numbers the save leaves, the receipt's word on a reference
 * that could have meant the row laid out at its number in `notes`; a run whose formula names a row the save deletes is
 * left out, with its problem.
 */
export function plusFormulas(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  problems: Problem[],
  notes: string[],
): SheetEdit[] {
  return edits.flatMap((e): SheetEdit[] => {
    if (e.kind !== "insert" || e.axis !== "rows" || e.values === null) return [e];
    const run = { axis: "rows" as const, after: e.after, count: e.count, text: e.from.after };
    const moves = edits.filter(
      (x) => (x.kind === "insert" || x.kind === "delete") && x.sheet === e.sheet,
    );
    const top = anchored(e.after, "rows", moves) + 1;
    const said: string[] = [];
    const values: Record<string, ValueInput>[] = [];
    for (const [k, row] of e.values.entries()) {
      const out: Record<string, ValueInput> = {};
      for (const [col, v] of Object.entries(row)) {
        out[col] = v;
        if (typeof v !== "string" || !v.startsWith("=")) continue;
        const cell: NewCell = {
          kind: "set",
          sheet: e.sheet,
          at: `${col}${e.after + 1 + k}`,
          value: v,
          expect: null,
          departure: false,
          from: { ...e.from, lines: [e.from.lines[k] ?? e.from.lines[0] ?? 0] },
          under: { axis: "rows", after: e.after },
        };
        const f = newLineFormula(model, edits, cell, cellKey(top + k, colOf(col)), run);
        if (f?.kind === "deleted") {
          problems.push({
            file: e.from.file,
            line: cell.from.lines[0] ?? null,
            text: `${cell.at}: ${v}`,
            why: `${f.problem}, so the row is not inserted: ${f.expected}`,
          });
          return [];
        }
        if (f === null) continue;
        out[col] = f.formula;
        said.push(...f.said);
      }
      values.push(out);
    }
    notes.push(...said);
    return [{ ...e, values } satisfies Insert];
  });
}
