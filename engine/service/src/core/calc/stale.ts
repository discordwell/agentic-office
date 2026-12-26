// A workbook changed outside the tools, its formulas worked out again: a script that writes a value leaves every
// formula over it with the result the file stored before, and the check at open then takes that stale result for
// Excel's, so a later write that reaches the formula leaves it with no value. A formula gets the engine's value where
// the change left its stored result as the version before it held it, and the engine agreed with that result then. One
// with no stored result gets the one it had where nothing it reads changed since, which is Excel's own, and else the
// engine's, where that agreed with the one it had. A result the change worked out again (Excel's own) stands, and so
// does each the engine cannot be trusted with, with every formula that reads one. What the program that saved the
// workbook could not work out is no result (unworked.ts).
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
import { mayBeStale, untouched } from "./may-be-stale.ts";
import { evaluateBook, stores, type BookEvaluation } from "./readings.ts";
import { valueEdits } from "./splice.ts";
import { withoutUnworked } from "./unworked.ts";

export interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

export interface StaleWorked {
  readonly edits: readonly PartEdit[];
  /** Each formula cell given a value, with the value it stored before and this one. `unworked`: that one was none of its own, as the program that saved it could not work it out. */
  readonly written: readonly { readonly at: CellAt; readonly was: CellValue | null; readonly now: CellValue; readonly unworked: boolean }[];
  /** Why the engine gave nothing, when it did not run to the end. */
  readonly notRun: string | null;
  /** The formula cells that the engine ran in a circle at, or that read one of those (keyOf). */
  readonly circular: ReadonlySet<string>;
}

type Ok = Extract<CalcOutcome, { ok: true }>;
/** `value`: the engine's, or, `kept`, the one the version before the change held. */
type Stale = Map<string, { readonly cell: CellModel; readonly value: EngineValue; readonly kept: boolean }>;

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

/** Each formula left stale or with no value, with the value it gets, before the spread. */
async function staleOf(
  now: Book,
  was: Book,
  outcome: Ok,
  agreed: (old: CellModel) => Promise<boolean>,
): Promise<Stale> {
  const book = bookFacts(now.model);
  const out: Stale = new Map();
  const lost = [...allCells(now.model)].some((c) => c.formula !== null && c.cached === null);
  const still = lost && now.model !== was.model ? untouched(now.model, was.model) : new Set();
  for (const c of allCells(now.model)) {
    const key = keyOf(c.at);
    const twin = twinOf(was.model, now.model, c);
    const old = twin?.formula?.stored === c.formula?.stored ? twin : undefined;
    if (c.cached === null && old?.cached != null && c.role === "own" && c.formula?.spill === null && still.has(key)) {
      out.set(key, { cell: c, value: old.cached, kept: true });
      continue;
    }
    const v = outcome.values.get(key);
    if (v === undefined || !computed(c, v, outcome, book, now.model)) continue;
    const isAsBefore = old !== undefined && old.cached !== null;
    if (c.cached === null ? !isAsBefore || (await agreed(old)) : isAsBefore && sameStored(old.cached, c.cached) && (await agreed(old)))
      out.set(key, { cell: c, value: v, kept: false });
  }
  return out;
}

/** Drops each value of the engine's in a cell that reads, at any depth, a formula whose own value is not the engine's. */
function spread(model: WorkbookModel, outcome: Ok, stale: Stale): void {
  const graph = graphOf(model);
  const queue: CellAt[] = [];
  for (const c of allCells(model)) {
    const key = keyOf(c.at);
    const given = stale.get(key);
    const own = given === undefined ? c.cached : given.kept ? asCellValue(given.value) : null;
    if (c.formula !== null && given?.kept !== false && !sameValue(outcome.values.get(key), own))
      queue.push(c.at);
  }
  for (let i = 0; i < queue.length; i++) {
    const at = queue[i] as CellAt;
    const range = { sheet: at.sheet, top: at.row, left: at.col, bottom: at.row, right: at.col };
    for (const d of graph.dependents(range)) if (stale.get(keyOf(d))?.kept === false && stale.delete(keyOf(d))) queue.push(d);
  }
}

/**
 * Each formula `now` holds whose stored result a change made outside the tools left stale, or left out, given its value;
 * `was` is the version the change was made on, evaluated only where the engine's value has one of its own to be held
 * against, and neither is where the cells alone show that none can be stale.
 */
export async function staleWorkedOut(
  held: Book,
  before: Book,
  calculator: Calculator,
  deadlineMs: number,
): Promise<StaleWorked> {
  const none = (notRun: string | null): StaleWorked => ({ edits: [], written: [], notRun, circular: new Set() });
  const now = { ...held, model: withoutUnworked(held.model, before.model) };
  const was = held.model === before.model ? now : { ...before, model: withoutUnworked(before.model, before.model) };
  if (!mayBeStale(now.model, was.model)) return none(null);
  const { outcome } = await evaluateBook(calculator, now.doc, now.model, deadlineMs);
  if (!outcome.ok) return none(outcome.detail);
  const first: { worked: BookEvaluation | null } = { worked: null };
  const agreed = async (old: CellModel): Promise<boolean> => {
    first.worked ??= await evaluateBook(calculator, was.doc, was.model, deadlineMs);
    return stores(old, first.worked);
  };
  const stale = await staleOf(now, was, outcome, agreed);
  const then = first.worked?.outcome;
  if (then?.ok === false) return none(then.detail);
  spread(now.model, outcome, stale);
  const stored = (c: CellModel): CellValue | null => held.model.sheets.find((s) => s.key === c.at.sheet)?.cells.get(c.at.row, c.at.col)?.cached ?? null;
  const writes = [...stale.values()].map(({ cell, value }) => ({ cell, value: asCellValue(value), had: stored(cell) })).filter((w) => !sameValue(w.value, w.had));
  return {
    edits: valueEdits(now.doc, now.model, writes),
    written: writes.map((w) => ({ at: w.cell.at, was: w.had, now: w.value, unworked: w.had !== null && w.cell.cached === null })),
    notRun: null,
    circular: new Set(outcome.circular),
  };
}
