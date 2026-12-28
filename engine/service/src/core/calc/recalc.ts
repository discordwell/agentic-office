// After every batch: the affected set, the workbook worked out under the batch deadline (readings.ts), and the
// value each affected cell gets in the file. The engine never writes the file; this returns the part edits the
// patch writer applies, and the facts the receipt carries.
import type {
  CalcOutcome,
  Calculator,
  EngineValue,
  OpenDocument,
  RecalcFacts,
  Trust,
} from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import type { DependencyGraph } from "../formula/index.ts";
import type { PartEdit } from "../opc/index.ts";
import { eachPart, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { affectedSet, graphOf } from "./affected.ts";
import { asCellValue, cellsIn, formulaCells, keyOf, sameValue, sheetOf } from "./cells.ts";
import { addressOf, recalcFacts, type Decided, type ValueDecision } from "./facts.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { takeKnown, workedOut } from "./known.ts";
import { calcFlagEdit, valueEdits } from "./splice.ts";
import { membersOf } from "./trust.ts";

export interface BatchInput {
  /** The draft after the batch's operations, before any value is written. */
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  /** Every cell the batch set. */
  readonly set: readonly CellAt[];
  /** Every formula a shift or a sheet rename rewrote. */
  readonly rewritten: readonly CellAt[];
  /**
   * Those of them that name a table or a column the draft before did not have: what the open check made of them, and of
   * every formula that reads them, was made without it, and says nothing now.
   */
  readonly named?: readonly CellAt[];
  /** The open check's trust of a formula cell at its address in this draft; undefined for a formula it did not see. */
  readonly trustAt: (at: CellAt) => Trust | undefined;
  /** Has the open check look at these cells of this draft before `trustAt` is asked of them; absent where it saw all. */
  readonly lookAt?: (cells: readonly CellAt[]) => Promise<void>;
  /** The draft before the batch, whose formulas may be worked out already. */
  readonly before?: WorkbookModel;
  /** The person's file set fullCalcOnLoad: the writer never clears it. */
  readonly baseFlag: boolean;
  readonly calculator: Calculator;
  readonly deadlineMs: number;
  /** The tool host's date, "2026-11-21": the receipt names it beside a value computed from TODAY or NOW. */
  readonly today: string;
  readonly placeOf?: (at: CellAt) => { label: string | null; header: string | null };
}
export interface BatchRecalc {
  readonly edits: readonly PartEdit[];
  readonly facts: RecalcFacts;
  /** Every cell whose <v> was written or removed. */
  readonly recalculated: readonly CellAt[];
  readonly fullCalcOnLoad: boolean;
  /** The values the decisions were made from. */
  readonly outcome: CalcOutcome;
}

const KEEP_TRUSTS: ReadonlySet<Trust> = new Set(["agrees", "no_cache", "volatile_env"]);

function untrusted(t: Trust, facts: ReturnType<typeof formulaFacts>): ValueDecision | null {
  const blank = (
    why: Extract<ValueDecision, { kind: "blank" }>["why"],
    detail: string,
  ): ValueDecision => ({
    kind: "blank",
    why,
    detail,
  });
  switch (t) {
    case "not_checked":
      return blank(
        "not_checked_at_open",
        "the engine could not check this workbook when it opened",
      );
    case "external":
      return blank("external_link", "its value comes from another workbook");
    case "unsupported":
      return blank("engine_lacks", facts?.lacks ?? "the engine does not compute it");
    case "risky_feature":
      return blank(
        "risky_feature",
        `it uses ${facts?.risky?.what ?? "a circular reference under iterative calculation"}`,
      );
    case "disagrees":
      return blank(
        "disagreed_at_open",
        "the engine disagreed with Excel's saved value when the file opened",
      );
    case "left_for_excel":
    case "volatile_env":
    case "no_cache":
    case "agrees":
      return null;
  }
}

interface Context {
  readonly input: BatchInput;
  readonly book: BookFacts;
  readonly outcome: Extract<CalcOutcome, { ok: true }>;
  readonly circular: ReadonlySet<string>;
  readonly own: ReadonlySet<string>;
  /** `named` and what reads them. */
  readonly anew: ReadonlySet<string>;
  /** The formulas outside the affected cells that these read, straight or through others that hold no value, in order. */
  readonly behind: readonly CellModel[];
}

function fromEngine(x: Context, c: CellModel, volatile: boolean): ValueDecision | "keep" {
  const key = keyOf(c.at);
  const lacking = x.outcome.unsupported.get(key);
  // The engine's own error text, #N/IMPL, or why ao does not work the cell out (readings.ts).
  const detail = lacking?.startsWith("#") === true ? `the engine gave ${lacking}` : lacking;
  if (detail !== undefined) return { kind: "blank", why: "engine_lacks", detail };
  if (x.circular.has(key))
    return { kind: "blank", why: "circular", detail: "a circular reference" };
  const v = x.outcome.values.get(key);
  if (v === undefined)
    return { kind: "blank", why: "engine_lacks", detail: "the engine gave it no value" };
  if (sameValue(v, c.cached)) return "keep";
  return { kind: "write", value: asCellValue(v), volatile };
}

function formulaDecision(x: Context, c: CellModel): ValueDecision | "keep" {
  const facts = formulaFacts(c, x.book);
  const key = keyOf(c.at);
  const opened = x.own.has(key) || x.anew.has(key) ? undefined : x.input.trustAt(c.at);
  // The values it reads now say anew whether it is left for Excel.
  const base = opened === "left_for_excel" ? undefined : opened;
  if (base === undefined) {
    if (facts?.external === true) return untrusted("external", facts) ?? "keep";
    if (facts?.lacks != null) return untrusted("unsupported", facts) ?? "keep";
    if (facts?.risky != null) return untrusted("risky_feature", facts) ?? "keep";
    return fromEngine(x, c, facts?.environment === true);
  }
  return untrusted(base, facts) ?? fromEngine(x, c, base === "volatile_env");
}

/** A spill keeps its size when the engine filled every member and nothing past its last row or column. */
function spillKept(x: Context, c: CellModel): boolean {
  const spill = c.formula?.spill;
  if (spill == null) return true;
  const sheet = sheetOf(x.input.model, c.at.sheet);
  const has = (row: number, col: number): boolean => {
    const k = keyOf({ sheet: c.at.sheet, row, col });
    return x.outcome.values.has(k) || x.outcome.unsupported.has(k);
  };
  for (let r = spill.top; r <= spill.bottom; r++)
    for (let col = spill.left; col <= spill.right; col++) {
      if (!has(r, col)) return false;
      const v = x.outcome.values.get(keyOf({ sheet: c.at.sheet, row: r, col }));
      if (sheet?.cells.get(r, col) === undefined && v !== undefined && v.kind !== "blank")
        return false;
    }
  const past = (row: number, col: number): boolean =>
    has(row, col) && sheet?.cells.get(row, col)?.formula == null;
  return !past(spill.bottom + 1, spill.left) && !past(spill.top, spill.right + 1);
}

function decideAll(x: Context, affected: readonly CellAt[]): Map<string, Decided> {
  const out = new Map<string, Decided>();
  const put = (cell: CellModel, decision: ValueDecision | "keep"): void => {
    if (decision !== "keep") out.set(keyOf(cell.at), { cell, decision });
  };
  for (const at of affected) {
    const c = sheetOf(x.input.model, at.sheet)?.cells.get(at.row, at.col);
    if (c === undefined) continue;
    if (c.role === "data_table_member") {
      if (c.cached !== null)
        put(c, { kind: "blank", why: "engine_lacks", detail: "IronCalc computes no data table" });
      continue;
    }
    if (c.formula === null) continue;
    let d = formulaDecision(x, c);
    const members = [...membersOf(x.input.model, c)];
    if (members.length > 0 && d !== "keep" && d.kind === "blank") {
      for (const m of members) if (m.cached !== null) put(m, d);
    } else if (!spillKept(x, c)) {
      d = { kind: "blank", why: "spill_resized", detail: "its spill would change size" };
      for (const m of members) if (m.cached !== null) put(m, d);
    } else
      for (const m of members) {
        const v: EngineValue | undefined = x.outcome.values.get(keyOf(m.at));
        if (v !== undefined && !sameValue(v, m.cached))
          put(m, { kind: "write", value: asCellValue(v), volatile: false });
      }
    put(c, d);
  }
  return out;
}

/** The formulas that `affected` read and that are not among them, and those that such a one with no value reads in turn. */
function behindOf(model: WorkbookModel, graph: DependencyGraph, affected: readonly CellAt[]): CellModel[] {
  const inAffected = new Set(affected.map(keyOf));
  const out = new Map<string, CellModel>();
  const read = new Set<string>();
  const queue = [...affected];
  for (const at of queue)
    for (const r of graph.precedents(at)) {
      const key = `${r.sheet}!${r.top},${r.left},${r.bottom},${r.right}`;
      const cells = read.has(key) ? undefined : sheetOf(model, r.sheet)?.cells;
      read.add(key);
      for (const c of cells === undefined ? [] : cellsIn(cells, r)) {
        if (c.formula === null || inAffected.has(keyOf(c.at)) || out.has(keyOf(c.at))) continue;
        out.set(keyOf(c.at), c);
        if (c.cached === null) queue.push(c.at);
      }
    }
  const tab = new Map(model.sheets.map((s, k) => [s.key, k]));
  return [...out.values()].sort((a, b) => (tab.get(a.at.sheet) ?? 0) - (tab.get(b.at.sheet) ?? 0) || a.at.row - b.at.row || a.at.col - b.at.col);
}

/**
 * A cell that reads a cell not computed here, or an untrusted formula the batch left alone, is not computed either:
 * its engine value came from a value the file does not hold. So it is with one that reads such a cell through others the
 * batch left alone, which hold no value for that reason.
 */
function spread(
  x: Context,
  graph: DependencyGraph,
  affected: readonly CellAt[],
  out: Map<string, Decided>,
): void {
  const inAffected = new Set(affected.map(keyOf));
  const queue: CellAt[] = [...out.values()]
    .filter((d) => d.decision.kind === "blank")
    .map((d) => d.cell.at);
  for (const c of x.behind) {
    const t = x.input.trustAt(c.at);
    if (t !== undefined && !KEEP_TRUSTS.has(t)) queue.push(c.at);
  }
  const model = x.input.model;
  const between = new Set<string>();
  for (let i = 0; i < queue.length; i++) {
    const from = queue[i] as CellAt;
    const detail = `it reads ${addressOf(model, from)}, which is not computed here`;
    for (const at of graph.dependents({
      sheet: from.sheet,
      top: from.row,
      left: from.col,
      bottom: from.row,
      right: from.col,
    })) {
      const key = keyOf(at);
      const c = sheetOf(model, at.sheet)?.cells.get(at.row, at.col);
      if (c === undefined || out.get(key)?.decision.kind === "blank") continue;
      if (!inAffected.has(key)) {
        if (c.formula !== null && c.cached === null && !between.has(key)) queue.push(at);
        between.add(key);
        continue;
      }
      const d: ValueDecision = { kind: "blank", why: "depends_on_not_computed", detail };
      out.set(key, { cell: c, decision: d });
      queue.push(at);
      for (const m of membersOf(model, c))
        if (m.cached !== null) {
          out.set(keyOf(m.at), { cell: m, decision: d });
          queue.push(m.at);
        }
    }
  }
}

/** Whether the draft holds a formula cell with no <v> once the decisions are written. */
function anyUncached(model: WorkbookModel, out: ReadonlyMap<string, Decided>): boolean {
  for (const { cell, decision } of out.values()) if (cell.formula !== null && decision.kind === "blank") return true;
  return model.sheets.some((s) =>
    eachPart(s.cells, "with no value", [], (p) => [...formulaCells(p)].filter((c) => c.cached === null))
      .flat()
      .some((c) => out.get(keyOf(c.at))?.decision.kind !== "write"),
  );
}

function flagEdits(input: BatchInput, uncached: boolean): { edits: PartEdit[]; on: boolean } {
  const on = input.baseFlag || uncached;
  if (on === input.model.calc.fullCalcOnLoad) return { edits: [], on };
  const edit = calcFlagEdit(input.doc, on);
  return { edits: edit === null ? [] : [edit], on };
}

export async function recalculate(input: BatchInput): Promise<BatchRecalc> {
  const graph = graphOf(input.model);
  const affected = affectedSet(input.model, graph, [...input.set, ...input.rewritten]);
  const behind = behindOf(input.model, graph, affected);
  // Looked at first: what the open check works out of the draft before stands for the formulas the batch did not reach.
  await input.lookAt?.([...affected, ...behind.map((c) => c.at)]);
  if (input.before !== undefined) takeKnown(input.before, input.model, affected);
  const { outcome, texts } = await workedOut(input.calculator, input.doc, input.model, affected, input.deadlineMs);
  const engine = `${input.calculator.engine.name} ${input.calculator.engine.version}`;
  if (!outcome.ok) {
    const blanked: Decided[] = [];
    for (const at of affected) {
      const c = sheetOf(input.model, at.sheet)?.cells.get(at.row, at.col);
      const member =
        c?.role === "spill_member" || c?.role === "array_member" || c?.role === "data_table_member";
      if (c !== undefined && (c.formula !== null || member) && c.cached !== null)
        blanked.push({
          cell: c,
          decision: {
            kind: "blank",
            why: outcome.why === "deadline" ? "deadline" : "load_failed",
            detail: outcome.detail,
          },
        });
    }
    const flag = flagEdits(
      input,
      anyUncached(input.model, new Map(blanked.map((d) => [keyOf(d.cell.at), d]))),
    );
    return {
      edits: [
        ...valueEdits(
          input.doc,
          input.model,
          blanked.map((d) => ({ cell: d.cell, value: null })),
        ),
        ...flag.edits,
      ],
      facts: { ran: false, why: outcome.why, detail: outcome.detail, blanked: blanked.length },
      recalculated: blanked.map((d) => d.cell.at),
      fullCalcOnLoad: flag.on,
      outcome,
    };
  }
  const x: Context = {
    input,
    behind,
    book: bookFacts(input.model),
    outcome,
    circular: new Set(outcome.circular),
    own: new Set(input.set.map(keyOf)),
    anew: new Set(graph.closure(input.named ?? []).map(keyOf)),
  };
  const out = decideAll(x, affected);
  spread(x, graph, affected, out);
  const decided = [...out.values()];
  const writes = decided.map((d) => ({
    cell: d.cell,
    value: d.decision.kind === "write" ? d.decision.value : null,
  }));
  const flag = flagEdits(input, anyUncached(input.model, out));
  return {
    edits: [...valueEdits(input.doc, input.model, writes), ...flag.edits],
    facts: recalcFacts({
      model: input.model,
      decided,
      own: x.own,
      engine,
      ms: outcome.ms,
      today: input.today,
      values: outcome.values,
      texts,
      placeOf: input.placeOf ?? (() => ({ label: null, header: null })),
    }),
    recalculated: decided.map((d) => d.cell.at),
    fullCalcOnLoad: flag.on,
    outcome,
  };
}
