// The one way core/calc works a workbook out: the engine evaluates it once, and where a formula converts a text that
// IronCalc may read otherwise than Excel (reading-pass.ts), the engine evaluates it again with Excel's reading of each
// such text written in place of the conversion, until the texts settle or the deadline passes. A book in which a sum
// leaves a crumb Excel makes 0 is worked out again with that 0 (last-sum.ts). The open check, a
// save's recalculation, the work-out of a file changed outside the tools and the session's check all evaluate here.
import type {
  CalcOutcome,
  CalcPackage,
  Calculator,
  EngineValue,
  OpenDocument,
} from "@agentic-office/contracts";
import type { SheetKey } from "@agentic-office/types";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { writtenOver } from "./branches.ts";
import { formulaCells, keyOf, sameValue } from "./cells.ts";
import { bookFacts, formulaFacts } from "./features.ts";
import { crumbsOf } from "./last-sum.ts";
import { leftForExcel } from "./left-for-excel.ts";
import { decideLookups } from "./lookup-order.ts";
import { engineFormula, NO_EDITS, writeCalcPackage, type PackageEdits } from "./package.ts";
import {
  decidePass,
  isArray,
  probeFormula,
  reachOf,
  type BookReading,
  type PassDecision,
  type ProbeNeed,
  type Swap,
  type TextRead,
} from "./reading-pass.ts";
import { AMERICAN, yearOf, type Whose } from "./region.ts";
import { Places } from "./sources.ts";
import { spelledBook } from "./spelled-names.ts";

export interface BookEvaluation {
  /** The values as Excel works them out; a cell whose texts ao cannot read as Excel does is among unsupported. */
  readonly outcome: CalcOutcome;
  /** Each text a formula converts, as Excel reads it. */
  readonly texts: readonly TextRead[];
  /** Those among unsupported that ao, not the engine, leaves for Excel, most by the values they read. */
  readonly left: ReadonlySet<string>;
  /** The values with the crumbs of sums kept (last-sum.ts), as another program stores them; null where no sum left one. */
  readonly crumbed: ReadonlyMap<string, EngineValue> | null;
}

/** Whether a cell stores the value the book is worked out to, or the one a program that keeps crumbs gives it. */
export const stores = (c: CellModel, { outcome, crumbed }: Pick<BookEvaluation, "outcome" | "crumbed">): boolean =>
  outcome.ok &&
  (sameValue(outcome.values.get(keyOf(c.at)), c.cached) || sameValue(crumbed?.get(keyOf(c.at)), c.cached));

/** Evaluations after the first, at most: each settles one more link of a chain of texts made from texts. */
const MORE = 3;
/** Sheet counts change with the probes' sheets. */
const COUNTS_SHEETS: ReadonlySet<string> = new Set(["SHEET", "SHEETS", "INFO"]);
const NOT_SETTLED = "its texts read as numbers did not settle while ao worked the workbook out";
const NO_TIME = "the engine did not finish working out Excel's reading of its texts";

type Ok = Extract<CalcOutcome, { ok: true }>;
interface Sent {
  readonly swaps: ReadonlyMap<string, Swap>;
  readonly probes: readonly ProbeNeed[];
  /** Each probe's cell in the package's values, by its site. */
  readonly where: ReadonlyMap<string, string>;
  readonly probeSheets: ReadonlySet<string>;
}
const NOTHING_SENT: Sent = {
  swaps: new Map(),
  probes: [],
  where: new Map(),
  probeSheets: new Set(),
};

function packageOf(
  { model, book, crumbs }: BookReading,
  d: Pick<PassDecision, "swaps" | "probes">,
): { readonly edits: PackageEdits; readonly sent: Sent } {
  const byCell = new Map<string, { cell: CellModel; swaps: Swap[] }>();
  for (const s of d.swaps.values()) {
    const key = keyOf(s.cell.at);
    byCell.set(key, { cell: s.cell, swaps: [...(byCell.get(key)?.swaps ?? []), s] });
  }
  const formulas = new Map(
    [...byCell].map(([key, { cell, swaps }]) => {
      const cuts = formulaFacts(cell, book)?.cuts ?? [];
      return [key, writtenOver(cell.formula?.stored ?? "", [...cuts, ...swaps])] as const;
    }),
  );
  const taken = new Set(model.sheets.map((s) => s.name.toLowerCase()));
  const top = model.sheets.reduce((n, s) => Math.max(n, Number(s.key)), 0);
  const probes: {
    name: string;
    key: SheetKey;
    cells: { row: number; col: number; formula: string; array: boolean }[];
  }[] = [];
  const nth = new Map<string, number>();
  const where = new Map<string, string>();
  for (const p of d.probes) {
    // Cells at one address of several sheets take a probe's sheet each, as a second probe of one cell does.
    const address = `${p.cell.at.row},${p.cell.at.col}`;
    const k = nth.get(address) ?? 0;
    nth.set(address, k + 1);
    let name = `ao probe ${k + 1}`;
    while (taken.has(name.toLowerCase())) name = `${name}'`;
    const sheet = (probes[k] ??= { name, key: (top + k + 1) as SheetKey, cells: [] });
    const { row, col } = p.cell.at;
    sheet.cells.push({ row, col, formula: p.formula, array: isArray(p.cell) });
    where.set(p.id, keyOf({ ...p.cell.at, sheet: sheet.key }));
  }
  const probeSheets = new Set(probes.map((p) => String(p.key)));
  return {
    edits: { formulas, probes, crumbs },
    sent: { swaps: d.swaps, probes: d.probes, where, probeSheets },
  };
}

/** The probes the last evaluation was not sent. */
function unsentProbes(d: PassDecision, sent: Sent): readonly ProbeNeed[] {
  const formulas = new Map(sent.probes.map((q) => [q.id, q.formula] as const));
  return d.probes.filter((p) => formulas.get(p.id) !== p.formula);
}

const sameSent = (d: PassDecision, sent: Sent): boolean =>
  d.swaps.size === sent.swaps.size &&
  [...d.swaps].every(([id, s]) => sent.swaps.get(id)?.literal === s.literal) &&
  d.probes.length === sent.probes.length &&
  unsentProbes(d, sent).length === 0;

/** The cells whose swaps or probes the decision changed from what the last evaluation was sent. */
function unsettled(d: PassDecision, sent: Sent): Set<string> {
  const out = new Set<string>();
  for (const [id, s] of d.swaps)
    if (sent.swaps.get(id)?.literal !== s.literal) out.add(keyOf(s.cell.at));
  for (const [id, s] of sent.swaps) if (!d.swaps.has(id)) out.add(keyOf(s.cell.at));
  for (const p of unsentProbes(d, sent)) out.add(keyOf(p.cell.at));
  return out;
}

/** What an evaluation leaves for the one after it: the readings of texts written into its formulas. */
interface Worked extends BookEvaluation {
  readonly swaps: ReadonlyMap<string, Swap>;
}

/** The evaluation as the workbook's: the probes' sheets gone, and each cell not computed among unsupported. */
function finish(
  outcome: Ok,
  sent: Sent,
  d: PassDecision,
  more: ReadonlyMap<string, string>,
): Worked {
  const own = (key: string): boolean => !sent.probeSheets.has(key.split("!")[0] ?? "");
  const unsupported = new Map([...outcome.unsupported].filter(([k]) => own(k)));
  const left = new Map([...d.notComputed, ...more]);
  for (const [k, why] of left) unsupported.set(k, why);
  return {
    outcome: {
      ...outcome,
      values: new Map([...outcome.values].filter(([k]) => own(k))),
      unsupported,
      circular: outcome.circular.filter(own),
      ...(outcome.spills === undefined ? {} : { spills: outcome.spills }),
    },
    texts: d.texts.filter((t) => !unsupported.has(t.at)),
    swaps: sent.swaps,
    left: new Set(left.keys()),
    crumbed: null,
  };
}

/** What the texts of a book need read: its facts, the year a date reads in, and the plans read so far. */
function readingOf(model: WorkbookModel, crumbs: ReadonlySet<string>, whose: Whose): BookReading {
  let probing = true;
  for (const c of formulaCells(model))
    if (c.formula?.functions.some((f) => COUNTS_SHEETS.has(f))) probing = false;
  return {
    model,
    book: bookFacts(model, whose),
    cx: { year: yearOf(whose, model.date1904), date1904: model.date1904, region: whose.region },
    plans: new Map(),
    forms: new Map(),
    places: new Places(model),
    probing,
    twoWays: new Map(),
    crumbs,
  };
}

const NOTHING_ASKED: Ok = { ok: true, ms: 0, values: new Map(), unsupported: new Map(), circular: [] };
const NOTHING_READ: Omit<Worked, "outcome"> = { texts: [], swaps: new Map(), left: new Set(), crumbed: null };
const NO_DECISION: PassDecision = {
  swaps: new Map(),
  probes: [],
  pending: false,
  notComputed: new Map(),
  texts: [],
};

/**
 * The workbook worked out with Excel's reading of each text its formulas convert, within `deadlineMs` in all. A book
 * whose formulas convert no such text takes the first evaluation as it is; past the deadline, the cells that convert
 * one are named, not read.
 */
async function withTexts(
  calculator: Calculator,
  doc: OpenDocument,
  b: BookReading,
  first: CalcPackage,
  deadlineMs: number,
): Promise<Worked> {
  const started = performance.now();
  const { model } = b;
  let outcome = await calculator.evaluate(first, deadlineMs);
  if (!outcome.ok) return { outcome, ...NOTHING_READ };
  let sent = NOTHING_SENT;
  for (let more = 0; ; more++) {
    const last: Ok = outcome;
    const reach = reachOf(b, last);
    if (more === 0 && reach.cells.length === 0)
      return { outcome: last, ...NOTHING_READ };
    if (deadlineMs - (performance.now() - started) <= 0) {
      const cut = new Map(reach.cells.map((c) => [keyOf(c.at), NO_TIME] as const));
      return finish(last, sent, NO_DECISION, cut);
    }
    const d = decidePass(b, last, reach, (id) => {
      const at = sent.where.get(id);
      return at === undefined ? undefined : last.values.get(at);
    });
    if (!d.pending && sameSent(d, sent)) return finish(last, sent, d, new Map());
    const left = deadlineMs - (performance.now() - started);
    const why = more >= MORE ? NOT_SETTLED : left <= 0 ? NO_TIME : null;
    const next = why === null ? packageOf(b, d) : null;
    const again =
      next === null
        ? null
        : await calculator.evaluate(writeCalcPackage(doc, model, next.edits, b.book), left);
    if (next === null || again === null || !again.ok) {
      const cut = why ?? NO_TIME;
      return finish(last, sent, d, new Map([...unsettled(d, sent)].map((k) => [k, cut])));
    }
    sent = next.sent;
    outcome = again;
  }
}

/**
 * The workbook worked out as Excel does, within `deadlineMs` in all; where the time does not reach to working it out
 * again without the crumbs of its sums, with them.
 */
export async function evaluateBook(
  calculator: Calculator,
  doc: OpenDocument,
  given: WorkbookModel,
  deadlineMs: number,
  whose: Whose = AMERICAN,
): Promise<BookEvaluation> {
  const started = performance.now();
  const model = spelledBook(given);
  // The engine reads the whole book, and a book with no formula has nothing for it.
  if (!formulaCells(model).some(engineFormula)) return { outcome: NOTHING_ASKED, texts: [], left: new Set(), crumbed: null };
  const crumbs = new Set<string>();
  let worked = await evaluated(calculator, doc, model, crumbs, deadlineMs, whose);
  const crumbed = worked.outcome.ok ? worked.outcome.values : null;
  for (let more = 0; more < MORE && worked.outcome.ok; more++) {
    const found = crumbsOf(model, worked.outcome.values).filter((k) => !crumbs.has(k));
    const time = deadlineMs - (performance.now() - started);
    if (found.length === 0 || time <= 0) return worked;
    for (const k of found) crumbs.add(k);
    const again = await evaluated(calculator, doc, model, crumbs, time, whose);
    if (!again.outcome.ok) return worked;
    worked = { ...again, crumbed };
  }
  return worked;
}

/**
 * One working out, with 0 for the crumb of each cell of `crumbs`: its texts read as Excel reads them, and each lookup of
 * the nearest value whose list does not settle the answer left out, one evaluation more telling where that hangs on a
 * value or a condition the formula works out.
 */
async function evaluated(
  calculator: Calculator,
  doc: OpenDocument,
  model: WorkbookModel,
  crumbs: ReadonlySet<string>,
  deadlineMs: number,
  whose: Whose,
): Promise<BookEvaluation> {
  const started = performance.now();
  const b = readingOf(model, crumbs, whose);
  const pkg = writeCalcPackage(doc, model, { ...NO_EDITS, crumbs }, b.book);
  const worked = await withTexts(calculator, doc, b, pkg, deadlineMs);
  const { outcome, texts, swaps } = worked;
  if (!outcome.ok) return worked;
  const first = decideLookups(b, outcome, () => undefined);
  let { notComputed } = first;
  const time = deadlineMs - (performance.now() - started);
  if (first.needs.length > 0 && time > 0) {
    const probes = first.needs.map((n) => ({
      id: n.id,
      cell: n.cell,
      formula: probeFormula(b, n.cell, n.t, n.node, swaps),
    }));
    const { edits, sent } = packageOf(b, { swaps, probes });
    const told = await calculator.evaluate(writeCalcPackage(doc, model, edits, b.book), time);
    const probe = (id: string): EngineValue | undefined =>
      told.ok ? told.values.get(sent.where.get(id) ?? "") : undefined;
    notComputed = decideLookups(b, outcome, probe).notComputed;
  }
  const more = new Map([...leftForExcel(model, outcome, pkg.leaves), ...pkg.refused, ...notComputed]);
  if (more.size === 0) return worked;
  const unsupported = new Map([...outcome.unsupported, ...more]);
  return {
    outcome: { ...outcome, unsupported },
    texts: texts.filter((t) => !unsupported.has(t.at)),
    left: new Set([...worked.left, ...more.keys()]),
    crumbed: null,
  };
}
