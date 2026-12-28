// What the formulas of a workbook come to, as far as somebody asked: the engine is given the formulas asked for and what
// they read (part.ts), and what it gave stays with the state of the workbook it was given. A later state takes over the
// values of the formulas that read nothing it has otherwise. What hangs on the clock or on chance is worked out each time.
import type { CalcOutcome, Calculator, EngineValue, OpenDocument, Trust } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { rowsApart, type CellModel, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { graphOf } from "./affected.ts";
import { allCells, cellsIn, keyOf } from "./cells.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { engineFormula } from "./package.ts";
import { partOf } from "./part.ts";
import type { TextRead } from "./reading-pass.ts";
import { evaluateBook, type BookEvaluation } from "./readings.ts";
import { trustOfCell } from "./trust.ts";

type Ok = Extract<CalcOutcome, { ok: true }>;

/** The values known of one state of a workbook, by cell key. */
class Known {
  readonly values: Map<string, EngineValue>;
  readonly unsupported: Map<string, string>;
  readonly circular: Set<string>;
  readonly left: Set<string>;
  /** The values with the crumbs of sums, where a sum left one. */
  readonly crumbed: Map<string, EngineValue>;
  readonly texts: Map<string, readonly TextRead[]>;
  /** The formulas that were worked out, those the engine gave nothing for too. */
  readonly asked: Set<string>;
  ms = 0;

  constructor(of?: Known) {
    this.values = new Map(of?.values);
    this.unsupported = new Map(of?.unsupported);
    this.circular = new Set(of?.circular);
    this.left = new Set(of?.left);
    this.crumbed = new Map(of?.crumbed);
    this.texts = new Map(of?.texts);
    this.asked = new Set(of?.asked);
  }

  forget(key: string): void {
    for (const held of [this.values, this.unsupported, this.circular, this.left, this.crumbed, this.texts, this.asked]) held.delete(key);
  }

  take(cells: Iterable<string>, { outcome, texts, left, crumbed }: BookEvaluation & { readonly outcome: Ok }): void {
    for (const key of cells) {
      this.forget(key);
      this.asked.add(key);
    }
    for (const [k, v] of outcome.values) this.values.set(k, v);
    for (const [k, why] of outcome.unsupported) this.unsupported.set(k, why);
    for (const k of outcome.circular) this.circular.add(k);
    for (const k of left) this.left.add(k);
    for (const [k, v] of crumbed ?? []) this.crumbed.set(k, v);
    for (const [k, all] of Map.groupBy(texts, (t) => t.at)) this.texts.set(k, all);
    this.ms = outcome.ms;
  }

  /** The value that may stand for the formula in what the engine is given. */
  plain(c: CellModel): EngineValue | undefined {
    const key = keyOf(c.at);
    const v = this.values.get(key);
    if (v === undefined || v.kind === "blank" || v.kind === "error") return undefined;
    if (this.unsupported.has(key) || this.circular.has(key)) return undefined;
    // A text that a part has to write otherwise than it reads may come back otherwise.
    return v.kind === "text" && /[^\x20-\ud7ff]|_x/u.test(v.s) ? undefined : v;
  }

  evaluation(): BookEvaluation & { readonly outcome: Ok } {
    return {
      outcome: { ok: true, ms: this.ms, values: this.values, unsupported: this.unsupported, circular: [...this.circular] },
      texts: [...this.texts.values()].flat(),
      left: this.left,
      crumbed: this.crumbed,
    };
  }
}

const KNOWN = new WeakMap<WorkbookModel, Known>();

/** Whether the formula, or one it reads at any depth, asks for the time or for chance. */
function fleetingIn(model: WorkbookModel, book: BookFacts, cells: Iterable<CellModel>): Set<string> {
  const own = [...cells].filter((c) => formulaFacts(c, book)?.environment === true).map((c) => c.at);
  return new Set(own.length === 0 ? [] : graphOf(model).closure(own).map(keyOf));
}

/**
 * What `wanted` come to, formulas and cells an array's answer is laid over, with the values of all they read: those not
 * known are worked out within `deadlineMs`. Where some formula of the book may read what nothing names, the whole book is.
 */
export async function workedOut(
  calculator: Calculator,
  doc: OpenDocument,
  model: WorkbookModel,
  wanted: readonly CellAt[],
  deadlineMs: number,
): Promise<BookEvaluation> {
  const known = KNOWN.get(model) ?? new Known();
  const cells = wanted.flatMap((at) => model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col) ?? []);
  const asks = cells.filter((c) => (c.formula !== null || c.role !== "own") && !known.asked.has(keyOf(c.at)));
  if (asks.length === 0) return known.evaluation();
  const part = partOf(model, graphOf(model), asks.map((c) => c.at), (c) => known.plain(c));
  const worked = await evaluateBook(calculator, doc, part ?? model, deadlineMs, model);
  if (!worked.outcome.ok) return worked;
  const all = part === null ? model : part;
  const own = [...allCells(all)].filter((c) => c.formula !== null || c.role !== "own");
  known.take([...own.map((c) => keyOf(c.at)), ...asks.map((c) => keyOf(c.at))], { ...worked, outcome: worked.outcome });
  const evaluation = known.evaluation();
  const fleeting = fleetingIn(model, bookFacts(model), own);
  if (fleeting.size === 0) {
    KNOWN.set(model, known);
    return evaluation;
  }
  const kept = new Known(known);
  for (const key of fleeting) kept.forget(key);
  KNOWN.set(model, kept);
  return evaluation;
}

const alike = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);
const hiddenRows = (s: SheetModel): number[] => [...s.rows].flatMap(([n, p]) => (p.hidden ? [n] : []));

/** What the engine is given of a cell, but for the value of a formula it works out. */
const givenOf = (c: CellModel | undefined): unknown =>
  c === undefined || (c.formula === null && c.cached === null) ? null : [c.role, c.formula?.storage, c.formula?.stored, c.formula?.spill, engineFormula(c) ? null : c.cached];

/** Whether the engine is given the same for a sheet of either workbook, but for the cells of `but`. */
function sheetAlike(a: SheetModel, b: SheetModel, but: ReadonlySet<string>): boolean {
  if (a === b) return true;
  if (a.key !== b.key || a.name !== b.name || a.kind !== b.kind || !alike(a.tables, b.tables) || !alike(a.autoFilter, b.autoFilter)) return false;
  if (a.rows !== b.rows && !alike(hiddenRows(a), hiddenRows(b))) return false;
  const apart = rowsApart(a.cells, b.cells);
  return [...new Set([...apart.was, ...apart.now])].every((row) => {
    const cols = new Set([...a.cells.row(row), ...b.cells.row(row)].map((c) => c.at.col));
    return [...cols].every((col) => but.has(keyOf({ sheet: a.key, row, col })) || alike(givenOf(a.cells.get(row, col)), givenOf(b.cells.get(row, col))));
  });
}

/**
 * What is known of `was` said of `now`, but for the cells `but`, which hold something else or read a cell that does:
 * where the two are otherwise the same workbook to the engine; else nothing is.
 */
export function takeKnown(was: WorkbookModel, now: WorkbookModel, but: readonly CellAt[] = []): void {
  const known = KNOWN.get(was);
  if (known === undefined || was === now || KNOWN.has(now)) return;
  const others = new Set(but.map(keyOf));
  const same =
    was.sheets.length === now.sheets.length &&
    was.date1904 === now.date1904 &&
    alike(was.calc.iterate, now.calc.iterate) &&
    was.calc.fullPrecision === now.calc.fullPrecision &&
    alike(was.names.map((n) => [n.name, n.scope, n.formula]), now.names.map((n) => [n.name, n.scope, n.formula])) &&
    was.sheets.every((s, k) => now.sheets[k] !== undefined && sheetAlike(s, now.sheets[k], others));
  if (!same) return;
  const taken = others.size === 0 ? known : new Known(known);
  for (const key of others) taken.forget(key);
  KNOWN.set(now, taken);
}

/** The trust of the formulas of an opened workbook, each looked at once somebody asks for it. */
export class TrustAsAsked {
  readonly #calculator: Calculator;
  readonly #doc: OpenDocument;
  readonly #model: WorkbookModel;
  readonly #trust = new Map<string, Trust>();
  #failed = false;

  constructor(calculator: Calculator, doc: OpenDocument, model: WorkbookModel) {
    this.#calculator = calculator;
    this.#doc = doc;
    this.#model = model;
  }

  /** Looks at these cells, so that `at` tells of them. */
  async look(cells: readonly CellAt[], deadlineMs: number): Promise<void> {
    const model = this.#model;
    const asked = cells.flatMap((at) => model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col) ?? []);
    const own = asked.filter((c) => c.formula !== null && !this.#trust.has(keyOf(c.at)));
    if (own.length === 0 || this.#failed) return;
    // An array's answer is held against every cell it is laid over.
    const members = own.flatMap(({ at: { sheet }, formula }) => {
      const cells = formula?.spill == null ? undefined : model.sheets.find((s) => s.key === sheet)?.cells;
      return formula?.spill == null || cells === undefined ? [] : [...cellsIn(cells, formula.spill)].map((c) => c.at);
    });
    const worked = await workedOut(this.#calculator, this.#doc, model, [...own.map((c) => c.at), ...members], deadlineMs);
    const { outcome } = worked;
    if (!outcome.ok) {
      this.#failed = true;
      return;
    }
    const book = bookFacts(model);
    const circular = new Set(outcome.circular);
    for (const c of own) this.#trust.set(keyOf(c.at), trustOfCell(c, book, outcome, worked, circular));
  }

  /** The trust of a cell that was looked at; undefined for one that holds no formula. */
  at(cell: CellAt): Trust | undefined {
    return this.#failed && this.#model.sheets.find((s) => s.key === cell.sheet)?.cells.get(cell.row, cell.col)?.formula != null ? "not_checked" : this.#trust.get(keyOf(cell));
  }
}
