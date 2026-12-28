// The trust map: the base worked out at open, every formula cell compared with Excel's stored value, and each
// cell given the first trust that fits, in TRUST_ORDER. Untrusted cells show Excel's value and are not computed
// once a write reaches them.
import {
  CALC_DEADLINES,
  TRUST_ORDER,
  type CalcOutcome,
  type EngineValue,
  type Calculator,
  type OpenDocument,
  type Trust,
  type TrustMap,
} from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { graphOf } from "./affected.ts";
import { formulaCells, keyOf, sheetOf } from "./cells.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { learnMadeReads } from "./made-reads.ts";
import { partOfBook } from "./part-of-book.ts";
import { evaluateBook, stores, type BookEvaluation } from "./readings.ts";
import { AMERICAN, type Whose } from "./region.ts";
import { LEFT } from "./rewriting.ts";

export interface TrustCheck {
  readonly trust: TrustMap;
  readonly engine: string;
  /** "ran", or why the evaluation gave nothing, in which case every formula cell is not_checked. */
  readonly ran: "ran" | "deadline" | "load_failed" | "engine_fault";
  readonly ms: number;
  readonly counts: Readonly<Record<Trust, number>>;
}

/** The members of a spill or array whose formula sits at `c`, which take the anchor's trust. */
export function* membersOf(model: WorkbookModel, c: CellModel): Iterable<CellModel> {
  const spill = c.formula?.spill;
  if (spill == null) return;
  const sheet = model.sheets.find((s) => s.key === c.at.sheet);
  for (let r = spill.top; r <= spill.bottom; r++)
    for (let col = spill.left; col <= spill.right; col++) {
      if (r === c.at.row && col === c.at.col) continue;
      const m = sheet?.cells.get(r, col);
      if (m !== undefined) yield m;
    }
}

export function trustOfCell(
  c: CellModel,
  book: BookFacts,
  outcome: Extract<CalcOutcome, { ok: true }>,
  worked: Pick<BookEvaluation, "outcome" | "left" | "crumbed">,
  circular: ReadonlySet<string>,
): Trust {
  const facts = formulaFacts(c, book);
  if (facts === null) return "agrees";
  if (facts.external) return "external";
  const key = keyOf(c.at);
  const engine = outcome.values.get(key);
  const unknownName =
    engine?.kind === "error" &&
    engine.e === "#NAME?" &&
    !(c.cached?.kind === "error" && c.cached.e === "#NAME?");
  if (facts.lacks === null && worked.left.has(key)) return "left_for_excel";
  if (facts.lacks !== null || outcome.unsupported.has(key) || unknownName) return "unsupported";
  if (facts.risky !== null) return "risky_feature";
  if (book.model.calc.iterate && circular.has(key)) return "risky_feature";
  if (facts.environment) return "volatile_env";
  // It reads a cell left for Excel.
  if (engine?.kind === "error" && engine.e === LEFT) return "left_for_excel";
  if (c.cached === null) return facts.forgets ? "external" : "no_cache";
  if (!stores(c, worked)) return "disagrees";
  for (const m of membersOf(book.model, c)) if (m.cached !== null && !stores(m, worked)) return "disagrees";
  return "agrees";
}

/** The trust of every formula cell of the model, given how the workbook works out. */
export function trustMap(
  model: WorkbookModel,
  worked: Pick<BookEvaluation, "outcome" | "left" | "crumbed">,
  whose: Whose = AMERICAN,
): TrustMap {
  const out = new Map<string, Trust>();
  const { outcome } = worked;
  const book = bookFacts(model, whose);
  const circular = new Set(outcome.ok ? outcome.circular : []);
  for (const c of formulaCells(model)) {
    out.set(keyOf(c.at), outcome.ok ? trustOfCell(c, book, outcome, worked, circular) : "not_checked");
  }
  return out;
}

/** The check of a file whose formulas are checked when a write reaches them (trustWhenAsked). */
export const NOT_ASKED: TrustCheck = { trust: new Map(), engine: "", ran: "ran", ms: 0, counts: trustCounts(new Map()) };

export function trustCounts(trust: TrustMap): Record<Trust, number> {
  const counts = Object.fromEntries(TRUST_ORDER.map((t) => [t, 0])) as Record<Trust, number>;
  for (const t of trust.values()) counts[t]++;
  return counts;
}

/** The trust of `cells` as another draft's addresses name them, `was` being their addresses there; null for a new one. */
export const askedAt =
  (ask: TrustAsk, was: (at: CellAt) => CellAt | null): TrustAsk =>
  async (cells) => {
    const there = new Map(cells.map((at) => [keyOf(at), was(at)] as const));
    const of = await ask([...there.values()].filter((at) => at !== null));
    const from = <T>(say: ((at: CellAt) => T | undefined) | undefined) => (at: CellAt): T | undefined => {
      const old = there.get(keyOf(at)) ?? null;
      return old === null ? undefined : say?.(old);
    };
    return Object.assign(from(of), { engine: from(of.engine), isUnstored: (at: CellAt) => from(of.isUnstored)(at) === true });
  };

/** The trust of a formula cell; undefined for one the base does not hold. */
export interface Trusted {
  (at: CellAt): Trust | undefined;
  /** What the engine makes of it in the base, where it was worked out. */
  readonly engine?: (at: CellAt) => EngineValue | undefined;
  /** Whether the base stores no result for it: there is none to hold ao's to, so what is made of it now tells its trust. */
  readonly isUnstored?: (at: CellAt) => boolean;
}
/** Says the trust of formula cells once it has worked out what it takes. */
export type TrustAsk = (cells: readonly CellAt[]) => Promise<Trusted>;

/**
 * The trust of the formulas of `model` that are asked for, each worked out once, from the values the file stores for
 * the cells it reads.
 */
export function trustWhenAsked(doc: OpenDocument, model: WorkbookModel, calculator: Calculator, deadlineMs: () => number, whose: Whose = AMERICAN): TrustAsk {
  const known = new Map<string, Trust>();
  const values = new Map<string, EngineValue>();
  const unstored = new Set<string>();
  const book = bookFacts(model, whose);
  return async (cells) => {
    const asked = cells.filter((at) => !known.has(keyOf(at)) && !unstored.has(keyOf(at)));
    // One that counts by the day has another value than the file's on another one: what reads it is held to the file's.
    const fresh = asked.filter((at) => {
      const c = sheetOf(model, at.sheet)?.cells.get(at.row, at.col);
      const facts = c === undefined ? null : formulaFacts(c, book);
      if (facts?.environment === true && !facts.external && facts.lacks === null && facts.risky === null) known.set(keyOf(at), "volatile_env");
      else if (c !== undefined && c.formula !== null && c.cached === null) unstored.add(keyOf(at));
      else return true;
      return false;
    });
    if (fresh.length > 0) {
      const started = performance.now();
      const opaque = new Set(graphOf(model).opaque.map(keyOf));
      if (fresh.some((at) => opaque.has(keyOf(at)))) await learnMadeReads(calculator, doc, model, [], deadlineMs(), whose);
      const part = partOfBook(model, fresh).model;
      const worked = await evaluateBook(calculator, doc, part, Math.max(1, deadlineMs() - (performance.now() - started)), whose);
      for (const [key, t] of trustMap(part, worked, whose)) if (!known.has(key)) known.set(key, t);
      if (worked.outcome.ok) for (const [key, v] of worked.outcome.values) if (!values.has(key)) values.set(key, v);
    }
    return Object.assign((at: CellAt) => known.get(keyOf(at)), { engine: (at: CellAt) => values.get(keyOf(at)), isUnstored: (at: CellAt) => unstored.has(keyOf(at)) });
  };
}

/** The check at open: the base worked out under the open deadline. The caller caches it by content hash. */
export async function checkAtOpen(
  doc: OpenDocument,
  model: WorkbookModel,
  calculator: Calculator,
  deadlineMs: number = CALC_DEADLINES.openMs,
  whose: Whose = AMERICAN,
): Promise<TrustCheck> {
  const worked = await evaluateBook(calculator, doc, model, deadlineMs, whose);
  const { outcome } = worked;
  const trust = trustMap(model, worked, whose);
  return {
    trust,
    engine: `${calculator.engine.name} ${calculator.engine.version}`,
    ran: outcome.ok ? "ran" : outcome.why,
    ms: outcome.ms,
    counts: trustCounts(trust),
  };
}
