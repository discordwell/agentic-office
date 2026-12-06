// The trust map: the base evaluated once at open, every formula cell compared with Excel's stored value, and each
// cell given the first trust that fits, in TRUST_ORDER. Untrusted cells show Excel's value and are not computed
// once a write reaches them.
import {
  CALC_DEADLINES,
  TRUST_ORDER,
  type CalcOutcome,
  type Calculator,
  type OpenDocument,
  type Trust,
  type TrustMap,
} from "@agentic-office/contracts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { allCells, keyOf, sameValue } from "./cells.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { writeCalcPackage } from "./package.ts";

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

function trustOfCell(
  c: CellModel,
  book: BookFacts,
  outcome: Extract<CalcOutcome, { ok: true }>,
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
  if (facts.lacks !== null || outcome.unsupported.has(key) || unknownName) return "unsupported";
  if (facts.risky !== null) return "risky_feature";
  if (book.model.calc.iterate && circular.has(key)) return "risky_feature";
  if (facts.environment) return "volatile_env";
  if (c.cached === null) return "no_cache";
  if (!sameValue(engine, c.cached)) return "disagrees";
  for (const m of membersOf(book.model, c))
    if (m.cached !== null && !sameValue(outcome.values.get(keyOf(m.at)), m.cached))
      return "disagrees";
  return "agrees";
}

/** The trust of every formula cell of the model, given the engine's evaluation of its calculation package. */
export function trustMap(model: WorkbookModel, outcome: CalcOutcome): TrustMap {
  const out = new Map<string, Trust>();
  const book = bookFacts(model);
  const circular = new Set(outcome.ok ? outcome.circular : []);
  for (const c of allCells(model)) {
    if (c.formula === null) continue;
    out.set(keyOf(c.at), outcome.ok ? trustOfCell(c, book, outcome, circular) : "not_checked");
  }
  return out;
}

export function trustCounts(trust: TrustMap): Record<Trust, number> {
  const counts = Object.fromEntries(TRUST_ORDER.map((t) => [t, 0])) as Record<Trust, number>;
  for (const t of trust.values()) counts[t]++;
  return counts;
}

/** The check at open: one evaluation of the base under the open deadline. The caller caches it by content hash. */
export async function checkAtOpen(
  doc: OpenDocument,
  model: WorkbookModel,
  calculator: Calculator,
  deadlineMs: number = CALC_DEADLINES.openMs,
): Promise<TrustCheck> {
  const outcome = await calculator.evaluate(writeCalcPackage(doc, model), deadlineMs);
  const trust = trustMap(model, outcome);
  return {
    trust,
    engine: `${calculator.engine.name} ${calculator.engine.version}`,
    ran: outcome.ok ? "ran" : outcome.why,
    ms: outcome.ms,
    counts: trustCounts(trust),
  };
}
