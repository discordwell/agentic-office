// The one way core/calc works a workbook out: the engine evaluates it once, and where a formula converts a text that
// IronCalc may read otherwise than Excel (reading-pass.ts), the engine evaluates it again with Excel's reading of each
// such text written in place of the conversion, until the texts settle or the deadline passes. The open check, a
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
import { allCells, keyOf } from "./cells.ts";
import { bookFacts } from "./features.ts";
import { leftForExcel } from "./left-for-excel.ts";
import { decideLookups } from "./lookup-order.ts";
import { writeCalcPackage, type PackageEdits } from "./package.ts";
import {
  decidePass,
  probeFormula,
  reachOf,
  type BookReading,
  type PassDecision,
  type ProbeNeed,
  type Swap,
  type TextRead,
} from "./reading-pass.ts";

export interface BookEvaluation {
  /** The values as Excel works them out; a cell whose texts ao cannot read as Excel does is among unsupported. */
  readonly outcome: CalcOutcome;
  /** Each text a formula converts, as Excel reads it. */
  readonly texts: readonly TextRead[];
}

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

/** The stored formula with each outermost swap's characters replaced by its literal. */
function swapped(c: CellModel, swaps: readonly Swap[]): string {
  const stored = c.formula?.stored ?? "";
  let out = "";
  let at = 0;
  for (const s of swaps.toSorted((a, z) => a.span[0] - z.span[0] || z.span[1] - a.span[1])) {
    if (s.span[0] < at) continue;
    out += stored.slice(at, s.span[0]) + s.literal;
    at = s.span[1];
  }
  return out + stored.slice(at);
}

function packageOf(
  model: WorkbookModel,
  d: Pick<PassDecision, "swaps" | "probes">,
): { readonly edits: PackageEdits; readonly sent: Sent } {
  const byCell = new Map<string, { cell: CellModel; swaps: Swap[] }>();
  for (const s of d.swaps.values()) {
    const key = keyOf(s.cell.at);
    byCell.set(key, { cell: s.cell, swaps: [...(byCell.get(key)?.swaps ?? []), s] });
  }
  const formulas = new Map([...byCell].map(([key, x]) => [key, swapped(x.cell, x.swaps)] as const));
  const taken = new Set(model.sheets.map((s) => s.name.toLowerCase()));
  const top = model.sheets.reduce((n, s) => Math.max(n, Number(s.key)), 0);
  const probes: {
    name: string;
    key: SheetKey;
    cells: { row: number; col: number; formula: string }[];
  }[] = [];
  const nth = new Map<string, number>();
  const where = new Map<string, string>();
  for (const p of d.probes) {
    const k = nth.get(keyOf(p.cell.at)) ?? 0;
    nth.set(keyOf(p.cell.at), k + 1);
    let name = `ao probe ${k + 1}`;
    while (taken.has(name.toLowerCase())) name = `${name}'`;
    const sheet = (probes[k] ??= { name, key: (top + k + 1) as SheetKey, cells: [] });
    sheet.cells.push({ row: p.cell.at.row, col: p.cell.at.col, formula: p.formula });
    where.set(p.id, keyOf({ ...p.cell.at, sheet: sheet.key }));
  }
  const probeSheets = new Set(probes.map((p) => String(p.key)));
  return {
    edits: { formulas, probes },
    sent: { swaps: d.swaps, probes: d.probes, where, probeSheets },
  };
}

const sameSent = (d: PassDecision, sent: Sent): boolean =>
  d.swaps.size === sent.swaps.size &&
  [...d.swaps].every(([id, s]) => sent.swaps.get(id)?.literal === s.literal) &&
  d.probes.length === sent.probes.length &&
  d.probes.every((p) => sent.probes.some((q) => q.id === p.id && q.formula === p.formula));

/** The cells whose swaps or probes the decision changed from what the last evaluation was sent. */
function unsettled(d: PassDecision, sent: Sent): Set<string> {
  const out = new Set<string>();
  for (const [id, s] of d.swaps)
    if (sent.swaps.get(id)?.literal !== s.literal) out.add(keyOf(s.cell.at));
  for (const [id, s] of sent.swaps) if (!d.swaps.has(id)) out.add(keyOf(s.cell.at));
  for (const p of d.probes)
    if (!sent.probes.some((q) => q.id === p.id && q.formula === p.formula))
      out.add(keyOf(p.cell.at));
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
  for (const [k, why] of [...d.notComputed, ...more]) unsupported.set(k, why);
  return {
    outcome: {
      ...outcome,
      values: new Map([...outcome.values].filter(([k]) => own(k))),
      unsupported,
      circular: outcome.circular.filter(own),
    },
    texts: d.texts.filter((t) => !unsupported.has(t.at)),
    swaps: sent.swaps,
  };
}

/** What the texts of a book need read: its facts, the year a date reads in, and the plans read so far. */
function readingOf(model: WorkbookModel): BookReading {
  let probing = true;
  for (const c of allCells(model))
    if (c.formula?.functions.some((f) => COUNTS_SHEETS.has(f))) probing = false;
  return {
    model,
    book: bookFacts(model),
    cx: { year: new Date().getUTCFullYear(), date1904: model.date1904 },
    plans: new Map(),
    forms: new Map(),
    probing,
  };
}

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
  if (!outcome.ok) return { outcome, texts: [], swaps: new Map() };
  let sent = NOTHING_SENT;
  for (let more = 0; ; more++) {
    const last: Ok = outcome;
    const reach = reachOf(b, last);
    if (more === 0 && reach.cells.length === 0)
      return { outcome: last, texts: [], swaps: new Map() };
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
    const next = why === null ? packageOf(model, d) : null;
    const again =
      next === null
        ? null
        : await calculator.evaluate(writeCalcPackage(doc, model, next.edits), left);
    if (next === null || again === null || !again.ok) {
      const cut = why ?? NO_TIME;
      return finish(last, sent, d, new Map([...unsettled(d, sent)].map((k) => [k, cut])));
    }
    sent = next.sent;
    outcome = again;
  }
}

/**
 * The workbook worked out as Excel does, within `deadlineMs` in all: its texts read as Excel reads them, and each
 * lookup of the nearest value whose list does not settle the answer left out, one evaluation more telling where that
 * hangs on a value or a condition the formula works out.
 */
export async function evaluateBook(
  calculator: Calculator,
  doc: OpenDocument,
  model: WorkbookModel,
  deadlineMs: number,
): Promise<BookEvaluation> {
  const started = performance.now();
  const b = readingOf(model);
  const pkg = writeCalcPackage(doc, model);
  const { outcome, texts, swaps } = await withTexts(calculator, doc, b, pkg, deadlineMs);
  if (!outcome.ok) return { outcome, texts };
  const first = decideLookups(b, outcome, () => undefined);
  let { notComputed } = first;
  const time = deadlineMs - (performance.now() - started);
  if (first.needs.length > 0 && time > 0) {
    const probes = first.needs.map((n) => ({
      id: n.id,
      cell: n.cell,
      formula: probeFormula(b, n.cell, n.t, n.node, swaps),
    }));
    const { edits, sent } = packageOf(model, { swaps, probes });
    const told = await calculator.evaluate(writeCalcPackage(doc, model, edits), time);
    const probe = (id: string): EngineValue | undefined =>
      told.ok ? told.values.get(sent.where.get(id) ?? "") : undefined;
    notComputed = decideLookups(b, outcome, probe).notComputed;
  }
  const left = new Map([...leftForExcel(model, outcome, pkg.leaves), ...pkg.refused, ...notComputed]);
  if (left.size === 0) return { outcome, texts };
  const unsupported = new Map([...outcome.unsupported, ...left]);
  return { outcome: { ...outcome, unsupported }, texts: texts.filter((t) => !unsupported.has(t.at)) };
}
