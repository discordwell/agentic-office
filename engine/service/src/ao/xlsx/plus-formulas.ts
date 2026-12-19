// A formula typed on a `+ |` line is in the folder's numbers, as a cell line under an insert line is: a number of the
// run's own rows names that new row (the row line above is `after`, so its first is `after + 1`), and every other
// reference names a row as the folder shows it. The insert writes a run's values once the save's inserts and deletes
// are made, so each formula goes in the numbers they leave; so does one the run writes over a formula column's fill.
// One that names a row the save deletes leaves its run unwritten, as a value no cell takes does.
import type { WorkbookModel } from "../../core/sml/index.ts";
import { parseA1, type ValueInput } from "@agentic-office/types";
import { anchored } from "./changed.ts";
import type { Problem, SheetEdit, Under } from "./edits.ts";
import { newLineFormula, type NewCell } from "./new-formula.ts";
import { cellKey } from "./sheet.ts";

type Insert = Extract<SheetEdit, { kind: "insert" }>;
type Over = Extract<SheetEdit, { kind: "set" }> & { readonly under: Under };

const isFormula = (v: ValueInput): v is string => typeof v === "string" && v.startsWith("=");

/** The cells a `+ |` run writes over its formula columns' fill: its own lines' cells under its insert (diff.ts). */
const overOf = (e: Insert, edits: readonly SheetEdit[]): Over[] =>
  edits.filter(
    (x): x is Over =>
      x.kind === "set" &&
      x.sheet === e.sheet &&
      x.under?.axis === "rows" &&
      x.under.after === e.after &&
      x.from.file === e.from.file &&
      e.from.lines.includes(x.from.lines[0] ?? 0),
  );

/**
 * The save's edits with each `+ |` run's formulas in the numbers the save leaves, the receipt's word on a reference
 * that could have meant the row laid out at its number in `notes`; a run whose formula names a row the save deletes is
 * left out, with its problem, and its cells over the fill with it.
 */
export function plusFormulas(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  problems: Problem[],
  notes: string[],
): SheetEdit[] {
  const now = new Map<SheetEdit, SheetEdit | null>();
  for (const e of edits) {
    if (e.kind !== "insert" || e.axis !== "rows" || e.values === null) continue;
    const run = { axis: "rows" as const, after: e.after, count: e.count, text: e.from.after };
    const moves = edits.filter(
      (x) => (x.kind === "insert" || x.kind === "delete") && x.sheet === e.sheet,
    );
    const top = anchored(e.after, "rows", moves) + 1;
    const said: string[] = [];
    let gone: Problem | null = null;
    /** A run's cell's formula in the numbers the save leaves; null when it is written as typed. */
    const read = (cell: NewCell): string | null => {
      const p = parseA1(cell.at);
      if (!p.ok) return null;
      const at = cellKey(top + p.range.top - e.after - 1, p.range.left);
      const f = newLineFormula(model, edits, cell, at, run);
      if (f?.kind === "deleted")
        gone ??= {
          file: e.from.file,
          line: cell.from.lines[0] ?? null,
          text: `${cell.at}: ${cell.value}`,
          why: `${f.problem}, so the row is not inserted: ${f.expected}`,
        };
      if (f?.kind !== "written") return null;
      said.push(...f.said);
      return f.formula;
    };
    const values = e.values.map((row, k) =>
      Object.fromEntries(
        Object.entries(row).map(([col, v]) => {
          if (!isFormula(v)) return [col, v];
          const from = { ...e.from, lines: [e.from.lines[k] ?? e.from.lines[0] ?? 0] };
          const cell: NewCell = {
            kind: "set",
            sheet: e.sheet,
            at: `${col}${e.after + 1 + k}`,
            value: v,
            expect: null,
            departure: false,
            from,
            under: { axis: "rows", after: e.after },
          };
          return [col, read(cell) ?? v];
        }),
      ),
    );
    const over = overOf(e, edits);
    for (const x of over) {
      const f = isFormula(x.value) ? read({ ...x, value: x.value }) : null;
      if (f !== null) now.set(x, { ...x, value: f });
    }
    if (gone !== null) {
      problems.push(gone);
      for (const x of [e, ...over]) now.set(x, null);
      continue;
    }
    notes.push(...said);
    now.set(e, { ...e, values } satisfies Insert);
  }
  return edits.flatMap((e) => {
    const x = now.get(e);
    return x === undefined ? [e] : x === null ? [] : [x];
  });
}
