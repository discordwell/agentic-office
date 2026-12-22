// A workbook changed outside the tools, its formulas worked out again: a script that writes a value leaves every
// formula over it with the result the file stored before, and the check at open then takes that stale result for
// Excel's, so a later write that reaches the formula leaves it with no value. A formula gets the engine's value where
// the change left its stored result as the version before it held it, and the engine agreed with that result then; one
// with no stored result gets it too. A result the change worked out again (Excel's own) stands, and so does each the
// engine cannot be trusted with, with every formula that reads one.
import type {
  CalcOutcome,
  Calculator,
  CellValue,
  EngineValue,
  OpenDocument,
} from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { graphOf } from "./affected.ts";
import { allCells, asCellValue, keyOf, sameValue } from "./cells.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { mayBeStale } from "./may-be-stale.ts";
import { evaluateBook, stores, type BookEvaluation } from "./readings.ts";
import { valueEdits } from "./splice.ts";

export interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

export interface StaleWorked {
  readonly edits: readonly PartEdit[];
  /** Each formula cell given the engine's value, with the value it stored before and the engine's. */
  readonly written: readonly { readonly at: CellAt; readonly was: CellValue | null; readonly now: CellValue }[];
  /** Why the engine gave nothing, when it did not run to the end. */
  readonly notRun: string | null;
}

type Ok = Extract<CalcOutcome, { ok: true }>;
type Stale = Map<string, { readonly cell: CellModel; readonly value: EngineValue }>;

/** The cell at the same sheet name and address in `book`. */
function twinOf(book: WorkbookModel, now: WorkbookModel, c: CellModel): CellModel | undefined {
  const name = now.sheets.find((s) => s.key === c.at.sheet)?.name;
  return book.sheets.find((s) => s.name === name)?.cells.get(c.at.row, c.at.col);
}

/** Whether an array formula of one cell gives more than that cell holds: its answer spills over the cells beside it. */
function spillsOver(c: CellModel, outcome: Ok, model: WorkbookModel): boolean {
  const cells = model.sheets.find((s) => s.key === c.at.sheet)?.cells;
  const { sheet, row, col } = c.at;
  return [{ sheet, row: row + 1, col }, { sheet, row, col: col + 1 }].some((at) => {
    const key = keyOf(at);
    return (outcome.values.has(key) || outcome.unsupported.has(key)) && cells?.get(at.row, at.col)?.formula == null;
  });
}

/** Whether the engine computes the cell as Excel does and gives it a value other than the stored one. */
function computed(c: CellModel, v: EngineValue, outcome: Ok, book: BookFacts, model: WorkbookModel): boolean {
  const key = keyOf(c.at);
  const f = formulaFacts(c, book);
  if (c.formula === null || c.role !== "own" || (c.formula.spill !== null && spillsOver(c, outcome, model))) return false;
  if (f !== null && (f.external || f.lacks !== null || f.risky !== null || f.environment))
    return false;
  if (outcome.unsupported.has(key) || outcome.circular.includes(key)) return false;
  return !sameValue(v, c.cached) && !(v.kind === "error" && v.e === "#NAME?");
}

const sameStored = (a: CellValue | null, b: CellValue | null): boolean =>
  JSON.stringify(a) === JSON.stringify(b);

/** Each formula left stale or with no value, with the engine's value, before the spread. */
async function staleOf(
  now: Book,
  was: Book,
  outcome: Ok,
  agreed: (old: CellModel) => Promise<boolean>,
): Promise<Stale> {
  const book = bookFacts(now.model);
  const out: Stale = new Map();
  for (const c of allCells(now.model)) {
    const v = outcome.values.get(keyOf(c.at));
    if (v === undefined || !computed(c, v, outcome, book, now.model)) continue;
    const old = twinOf(was.model, now.model, c);
    const left =
      old !== undefined &&
      old.formula?.stored === c.formula?.stored &&
      sameStored(old.cached, c.cached);
    if (c.cached === null || (left && (await agreed(old))))
      out.set(keyOf(c.at), { cell: c, value: v });
  }
  return out;
}

/** Drops each stale cell that reads, at any depth, a formula left as it is whose engine value differs from its own. */
function spread(model: WorkbookModel, outcome: Ok, stale: Stale): void {
  const graph = graphOf(model);
  const queue: CellAt[] = [];
  for (const c of allCells(model)) {
    const key = keyOf(c.at);
    if (c.formula !== null && !stale.has(key) && !sameValue(outcome.values.get(key), c.cached))
      queue.push(c.at);
  }
  for (let i = 0; i < queue.length; i++) {
    const at = queue[i] as CellAt;
    const range = { sheet: at.sheet, top: at.row, left: at.col, bottom: at.row, right: at.col };
    for (const d of graph.dependents(range)) if (stale.delete(keyOf(d))) queue.push(d);
  }
}

/**
 * Each formula `now` holds whose stored result a change made outside the tools left stale, given the engine's value;
 * `was` is the version the change was made on, evaluated only when a formula's stored result is as it held it, and
 * neither is where the cells alone show that none can be stale.
 */
export async function staleWorkedOut(
  now: Book,
  was: Book,
  calculator: Calculator,
  deadlineMs: number,
): Promise<StaleWorked> {
  const none = (notRun: string | null): StaleWorked => ({ edits: [], written: [], notRun });
  if (!mayBeStale(now.model, was.model)) return none(null);
  const { outcome } = await evaluateBook(calculator, now.doc, now.model, deadlineMs);
  if (!outcome.ok) return none(outcome.detail);
  const held: { before: BookEvaluation | null } = { before: null };
  const agreed = async (old: CellModel): Promise<boolean> => {
    held.before ??= await evaluateBook(calculator, was.doc, was.model, deadlineMs);
    return stores(old, held.before);
  };
  const stale = await staleOf(now, was, outcome, agreed);
  const before = held.before?.outcome;
  if (before?.ok === false) return none(before.detail);
  spread(now.model, outcome, stale);
  const writes = [...stale.values()];
  return {
    edits: valueEdits(
      now.doc,
      now.model,
      writes.map((w) => ({ cell: w.cell, value: asCellValue(w.value) })),
    ),
    written: writes.map((w) => ({ at: w.cell.at, was: w.cell.cached, now: asCellValue(w.value) })),
    notRun: null,
  };
}
