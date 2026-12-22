// A formula typed on a `+ |` line is in the folder's numbers, as a cell line under an insert line is: a number of the
// run's own rows names that new row (the row line above is `after`, so its first is `after + 1`), and every other
// reference names a row as the folder shows it. The insert writes a run's values once the save's inserts and deletes
// are made, so each formula goes in the numbers they leave. One the run writes over a formula column's fill goes once
// the rows are in, as do a run's cells whose insert was refused for one of them (apart.ts): each is read then.
import type { WorkbookModel } from "../../core/sml/index.ts";
import { columnNumber, parseA1, type ValueInput } from "@agentic-office/types";
import { anchored, mapped } from "./changed.ts";
import type { Problem, SheetEdit, TypedCell, Under } from "./edits.ts";
import { newLineFormula, type NewCell, type Run } from "./new-formula.ts";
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

/** A new row's cell as an edit of its own, in the numbers of the run that adds its row; `text`: as its line has it. */
export function runCell(e: Insert, k: number, col: string, { value, text }: TypedCell): Over {
  const [line = 0, after] = [e.from.lines[k] ?? e.from.lines[0], e.after];
  return {
    kind: "set",
    sheet: e.sheet,
    at: `${col}${after + 1 + k}`,
    value,
    expect: null,
    departure: !isFormula(value),
    from: { file: e.from.file, lines: [line], before: "", after: text },
    under: { axis: "rows", after },
    plus: e.plus ?? { count: e.count, text: e.from.after },
    of: e,
  };
}

/** A run's rows, as a formula of one of its cells counts them. */
export const runOf = (e: NewCell): Run | undefined =>
  e.plus === undefined ? undefined : { axis: "rows", after: e.under.after, ...e.plus };

const isNewCell = (e: Over): e is NewCell => isFormula(e.value);

/** What a save makes of one run: the insert as it goes, null when it does not, and its cells over the fill left out. */
interface RunRead {
  readonly insert: Insert | null;
  readonly out: readonly SheetEdit[];
  readonly problems: readonly Problem[];
  readonly said: readonly string[];
}

/**
 * A run read against the save's other `edits`. A value in a column the save deletes goes nowhere, and its row goes in
 * without it. A formula that names a row the save deletes cannot be written: its line waits when it is the run's only
 * one, else its cell stays empty.
 */
function runRead(model: WorkbookModel, e: Insert, edits: readonly SheetEdit[]): RunRead {
  const moves = edits.filter((x) => (x.kind === "insert" || x.kind === "delete") && x.sheet === e.sheet);
  const top = anchored(e.after, "rows", moves) + 1;
  const [problems, said, out]: [Problem[], string[], SheetEdit[]] = [[], [], []];
  let waits = false;
  const no = (cell: Over, why: string, nowhere: { readonly anew?: true } = {}): null => {
    const [line = null] = cell.from.lines;
    problems.push({ file: e.from.file, line, text: `${cell.at}: ${cell.from.after}`, why, whole: true, ...nowhere });
    return null;
  };
  /** The value of one of the run's cells as the insert writes it, null for none. */
  const read = (cell: Over): ValueInput => {
    const p = parseA1(cell.at);
    if (!p.ok || !isNewCell(cell)) return cell.value;
    const at = cellKey(top + p.range.top - e.after - 1, p.range.left);
    const f = newLineFormula(model, edits, cell, at, runOf(cell));
    if (f?.kind === "deleted") {
      waits ||= e.count === 1;
      return no(cell, `${f.problem}, so ${e.count === 1 ? "the row is not inserted" : "the row goes in without it"}: ${f.expected}`);
    }
    if (f?.kind !== "written") return cell.value;
    if (cell.of !== undefined) said.push(...f.said);
    return f.formula;
  };
  const values = (e.typed ?? []).map((row, k) =>
    Object.fromEntries(
      Object.entries(row).flatMap(([col, x]) => {
        const cell = runCell(e, k, col, x);
        const gone = mapped(columnNumber(col), "cols", moves) === null;
        const v = gone
          ? no(cell, `column ${col} is one this save deletes, so the row goes in without it`, { anew: true })
          : read(cell);
        return v === null ? [] : [[col, v]];
      }),
    ),
  );
  for (const x of overOf(e, edits)) if (read(x) === null) out.push(x);
  return waits
    ? { insert: null, out: overOf(e, edits), problems, said: [] }
    : { insert: { ...e, values }, out, problems, said };
}

/**
 * The save's edits with each `+ |` run's formulas in the numbers the save leaves, the receipt's word on a reference
 * that could have meant the row laid out at its number in `notes`; what a run does not write is in `problems`.
 */
export function plusFormulas(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  problems: Problem[],
  notes: string[],
): SheetEdit[] {
  const now = new Map<SheetEdit, SheetEdit | null>();
  for (const e of edits) {
    if (e.kind !== "insert" || e.axis !== "rows" || e.typed === undefined) continue;
    const r = runRead(model, e, edits);
    problems.push(...r.problems);
    notes.push(...r.said);
    now.set(e, r.insert);
    for (const x of r.out) now.set(x, null);
  }
  return edits.flatMap((e) => {
    const x = now.get(e);
    return x === undefined ? [e] : x === null ? [] : [x];
  });
}
