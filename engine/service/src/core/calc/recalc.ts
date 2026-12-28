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
import type { Area, CellAt, RangeAt, XfIndex } from "@agentic-office/types";
import type { DependencyGraph } from "../formula/index.ts";
import type { PartEdit } from "../opc/index.ts";
import { cellWith } from "../sml/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { affectedSet, graphOf } from "./affected.ts";
import { asCellValue, cellsWithout, keyOf, sameValue, sheetOf, withCells } from "./cells.ts";
import { toldAs } from "./made-told.ts";
import { addressOf, recalcFacts, type Decided, type ValueDecision } from "./facts.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { nameOf } from "./named.ts";
import { cellsByTheDay } from "./spelled-names.ts";
import { partOfBook } from "./part-of-book.ts";
import { evaluateBook, type BookEvaluation } from "./readings.ts";
import type { Whose } from "./region.ts";
import { calcFlagEdit, valueEdits } from "./splice.ts";
import { learnMadeReads, readOtherwise, type Moved } from "./made-reads.ts";
import { membersOf, trustOfCell, type TrustAsk, type Trusted } from "./trust.ts";

export interface BatchInput {
  /** The draft after the batch's operations, before any value is written. */
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  /** Every cell the batch set. */
  readonly set: readonly CellAt[];
  /** Those whose answer has no room where it would lie, as an evaluation before told. */
  readonly blocked?: readonly CellAt[];
  /** Those of them whose formula may fill several cells or one: one that fills just its own is a plain formula. */
  readonly untold?: readonly CellAt[];
  /** Every formula a shift or a sheet rename rewrote. */
  readonly rewritten: readonly CellAt[];
  /**
   * Those of them that name a table or a column the draft before did not have: what the open check made of them, and of
   * every formula that reads them, was made without it, and says nothing now.
   */
  readonly named?: readonly CellAt[];
  /** Where the batch moved lines or sheets, the draft it began from. */
  readonly moved?: Moved;
  /** What the trust check of the file as it was says of formula cells at their addresses in this draft. */
  readonly trusted: TrustAsk;
  /** The person's file set fullCalcOnLoad: the writer never clears it. */
  readonly baseFlag: boolean;
  readonly calculator: Calculator;
  /** Whose Excel the formulas are worked out for; that of the United States where it is left out. */
  readonly whose?: Whose;
  readonly deadlineMs: number;
  /** The tool host's date, "2026-11-21": the receipt names it beside a value computed from TODAY or NOW. */
  readonly today: string;
  /** Whether a cell that is not worked out here keeps the value it has, for a reader; a save leaves it with none. */
  readonly keeps?: boolean;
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
  readonly trustAt: Trusted;
  /** The cells the batch reaches by what they read: any other of the affected ones only may read a changed cell. */
  readonly reached: ReadonlySet<string>;
  readonly book: BookFacts;
  readonly outcome: Extract<CalcOutcome, { ok: true }>;
  readonly worked: BookEvaluation;
  readonly circular: ReadonlySet<string>;
  readonly own: ReadonlySet<string>;
  /** `named` and what reads them. */
  readonly anew: ReadonlySet<string>;
  /** Formulas found to have no room for their answer, which the engine laid out all the same. */
  readonly blocked: CellAt[];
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

/** Whether the engine makes something else of a cell than of the same one before the batch. */
function cameOtherwise(x: Context, at: CellAt): boolean {
  const [was, now] = [x.trustAt.engine?.(at), x.outcome.values.get(keyOf(at))];
  return was !== undefined && now !== undefined && JSON.stringify(was) !== JSON.stringify(now);
}

const stoodSaid = (model: WorkbookModel, stood: ReadonlyMap<string, CellAt>): { readonly stood?: readonly string[] } =>
  stood.size === 0 ? {} : { stood: [...stood.values()].map((at) => addressOf(model, at)) };

function formulaDecision(x: Context, c: CellModel): ValueDecision | "keep" {
  const facts = formulaFacts(c, x.book);
  const key = keyOf(c.at);
  const opened = x.own.has(key) || x.anew.has(key) ? undefined : x.trustAt.isUnstored?.(c.at) === true ? trustOfCell(cellWith(c, { cached: null }), x.book, x.outcome, x.worked, x.circular) : x.trustAt(c.at);
  // The values it reads now say anew whether it is left for Excel.
  const base = opened === "left_for_excel" ? undefined : opened;
  if (base === undefined) {
    if (facts?.external === true || facts?.forgets === true) return untrusted("external", facts) ?? "keep";
    if (facts?.lacks != null) return untrusted("unsupported", facts) ?? "keep";
    if (facts?.risky != null) return untrusted("risky_feature", facts) ?? "keep";
    return fromEngine(x, c, facts?.environment === true);
  }
  // A name that the engine does not know is no error of a file that never had a value for the formula.
  const made = base === "no_cache" ? x.outcome.values.get(key) : undefined;
  if (made?.kind === "error" && made.e === "#NAME?") return untrusted("unsupported", facts) ?? "keep";
  // One whose cells no text of it says, and that the engine makes of what it made before, was not reached.
  if (base === "disagrees" && !x.reached.has(key) && x.outcome.values.has(key) && x.trustAt.engine?.(c.at) !== undefined && !cameOtherwise(x, c.at)) return "keep";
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

/** A cell of a sheet, or as it would stand there with nothing in it. */
function cellAt(sheet: SheetModel, row: number, col: number): CellModel {
  const xf = sheet.rows.get(row)?.xf ?? sheet.cols.get(col)?.xf ?? (0 as XfIndex);
  return sheet.cells.get(row, col) ?? { at: { sheet: sheet.key, row, col }, input: { kind: "empty" }, cached: null, xf, formula: null, cm: null, vm: null, rich: false, role: "spill_member" };
}

/**
 * A formula of several values whose answer lies over other cells than it did: its own value with those cells, a value for
 * each of them, and those it leaves. Null where the engine tells no size, or a joined cell or a table stands in its way.
 */
function respilled(x: Context, c: CellModel): Decided[] | "blocked" | null {
  const f = c.formula;
  const key = keyOf(c.at);
  const [to, own] = [x.outcome.spills?.get(key), x.outcome.values.get(key)];
  const sheet = sheetOf(x.input.model, c.at.sheet);
  if (f?.storage !== "dynamic_array" || to === undefined || own === undefined || sheet === undefined) return null;
  if (to.top !== c.at.row || to.left !== c.at.col) return null;
  const meets = (a: Area): boolean => a.top <= to.bottom && to.top <= a.bottom && a.left <= to.right && to.left <= a.right;
  const members = [...membersOf(x.input.model, c)].filter((m) => m.cached !== null);
  // In a table, or over joined cells, an answer of several values has no room.
  if ((to.bottom > to.top || to.right > to.left) && [...sheet.merges, ...sheet.tables.map((t) => t.range)].some(meets))
    return "blocked";
  const out: Decided[] = [{ cell: c, decision: { kind: "write", value: asCellValue(own), volatile: false, over: to } }];
  for (let row = to.top; row <= to.bottom; row++)
    for (let col = to.left; col <= to.right; col++) {
      if (row === to.top && col === to.left) continue;
      const v = x.outcome.values.get(keyOf({ sheet: c.at.sheet, row, col }));
      const cell = cellAt(sheet, row, col);
      if (v === undefined || cell.formula !== null || (cell.role === "own" && cell.input.kind !== "empty")) return null;
      if (cell.cached === null || !sameValue(v, cell.cached)) out.push({ cell, decision: { kind: "write", value: asCellValue(v), volatile: false } });
    }
  for (const m of members) if (m.at.row > to.bottom || m.at.col > to.right) out.push({ cell: m, decision: { kind: "gone" } });
  return out;
}

function decideAll(x: Context, affected: readonly CellAt[]): Map<string, Decided> {
  const out = new Map<string, Decided>();
  const put = (cell: CellModel, decision: ValueDecision | "keep"): void => {
    if (decision !== "keep") out.set(keyOf(cell.at), { cell, decision });
  };
  const [left, laid]: [Decided[], RangeAt[]] = [[], []];
  const untold = new Set((x.input.untold ?? []).map(keyOf));
  const blocked = new Set((x.input.blocked ?? []).map(keyOf));
  for (const at of affected) {
    const c = sheetOf(x.input.model, at.sheet)?.cells.get(at.row, at.col);
    if (c === undefined) continue;
    const to = untold.has(keyOf(at)) ? x.outcome.spills?.get(keyOf(at)) : undefined;
    if (to !== undefined && to.top === to.bottom && to.left === to.right) {
      const d = formulaDecision(x, c);
      put(c, d === "keep" ? d : d.kind === "write" ? { ...d, over: null } : d);
      continue;
    }
    if (blocked.has(keyOf(at))) {
      put(c, { kind: "write", value: { kind: "error", e: "#SPILL!" }, volatile: false, over: { top: at.row, bottom: at.row, left: at.col, right: at.col } });
      for (const m of membersOf(x.input.model, c)) if (m.cached !== null) left.push({ cell: m, decision: { kind: "gone" } });
      continue;
    }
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
      const anew = d !== "keep" && d.kind === "blank" ? null : respilled(x, c);
      if (anew === "blocked") {
        x.blocked.push(c.at);
        continue;
      }
      if (anew !== null) {
        for (const r of anew) {
          if (r.decision.kind === "gone") left.push(r);
          else put(r.cell, r.decision);
          if (r.decision.kind === "write" && r.decision.over != null) laid.push({ sheet: at.sheet, ...r.decision.over });
        }
        continue;
      }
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
  // A cell that one answer leaves another may lie over now, or hold what the batch wrote.
  for (const g of left) if (!out.has(keyOf(g.cell.at)) && !laid.some((a) => a.sheet === g.cell.at.sheet && a.top <= g.cell.at.row && g.cell.at.row <= a.bottom && a.left <= g.cell.at.col && g.cell.at.col <= a.right)) put(g.cell, g.decision);
  return out;
}

/**
 * A cell that reads one not computed here is not computed either: the file holds no value for it to read. So it is with
 * one that reads a formula the batch left alone, `beside`, whose value the file does not store and ao cannot work out.
 */
function spread(
  x: Context,
  graph: DependencyGraph,
  affected: readonly CellAt[],
  beside: readonly CellAt[],
  out: Map<string, Decided>,
): void {
  const inAffected = new Set(affected.map(keyOf));
  const queue: CellAt[] = [...out.values()]
    .filter((d) => d.decision.kind === "blank")
    .map((d) => d.cell.at);
  const model = x.input.model;
  for (const at of beside) {
    const c = sheetOf(model, at.sheet)?.cells.get(at.row, at.col);
    if (c === undefined || c.cached !== null || inAffected.has(keyOf(at))) continue;
    const d = formulaDecision(x, c);
    if (d !== "keep" && d.kind === "blank") queue.push(at);
  }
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

/** Cells that hold TODAY or NOW and are looked at one by one, at most; of more, all are worked out where one is read. */
const ONE_BY_ONE = 200;

/**
 * The affected cells with those that hold TODAY or NOW and are read by one of them, and what else reads these: a cell
 * worked out today from the day before's would be of neither day.
 */
function withItsDay(model: WorkbookModel, graph: DependencyGraph, seeds: readonly CellAt[], opaque: readonly CellAt[], isDayGiven: boolean): readonly CellAt[] {
  const affected = affectedSet(model, graph, seeds, opaque);
  const reached = new Set(affected.map(keyOf));
  const days = cellsByTheDay(model).map((c) => c.at).filter((at) => !reached.has(keyOf(at)));
  const isRead = (of: readonly CellAt[]): boolean => graph.closure(of).some((at) => reached.has(keyOf(at)));
  if (days.length === 0) return affected;
  // Where the day is given, every cell that says it says that one, as Excel has it after any change.
  if (isDayGiven) return affectedSet(model, graph, [...seeds, ...days], opaque);
  if (!isRead(days)) return affected;
  const read = days.length > ONE_BY_ONE ? days : days.filter((at) => isRead([at]));
  return affectedSet(model, graph, [...seeds, ...read], opaque);
}

/** Whether ao can work the formula out at all, by its text. */
function isWorkedOut(c: CellModel, book: BookFacts): boolean {
  const facts = formulaFacts(c, book);
  // A name the workbook does not have, and no word of LET's or LAMBDA's own.
  if (c.formula?.refs.some((r) => r.kind === "name" && !/^_xlpm\./iu.test(r.name) && nameOf(book.model, r.name, r.sheet ?? c.at.sheet) === undefined) === true) return false;
  return facts === null || (!facts.external && facts.lacks === null && facts.risky === null);
}

/** Whether the draft holds a formula cell with no <v> once the decisions are written. */
function anyUncached(model: WorkbookModel, out: ReadonlyMap<string, Decided>): boolean {
  for (const { cell, decision } of out.values()) if (cell.formula !== null && decision.kind === "blank") return true;
  return cellsWithout(model).some((c) => out.get(keyOf(c.at))?.decision.kind !== "write");
}

function flagEdits(input: BatchInput, uncached: boolean): { edits: PartEdit[]; on: boolean } {
  const on = input.baseFlag || uncached;
  if (on === input.model.calc.fullCalcOnLoad) return { edits: [], on };
  const edit = calcFlagEdit(input.doc, on);
  return { edits: edit === null ? [] : [edit], on };
}

/** The workbook with #SPILL! in the place of formulas whose answer has no room. */
function withoutRoom(model: WorkbookModel, blocked: readonly CellAt[]): WorkbookModel {
  const cells = blocked.flatMap((at): [CellModel, CellModel][] => {
    const c = sheetOf(model, at.sheet)?.cells.get(at.row, at.col);
    return c?.formula == null ? [] : [[c, cellWith(c, { cm: null, formula: { ...c.formula, storage: "plain", spill: null, stored: "#SPILL!", refs: [], functions: [], volatile: "none" } })]];
  });
  return cells.length === 0 ? model : toldAs(withCells(model, new Map(cells)), model);
}

/** So often, at most, an answer that lies over other cells than before has what reads those worked out with it. */
const ROUNDS = 4;

export async function recalculate(input: BatchInput, round = 1): Promise<BatchRecalc> {
  const started = performance.now();
  const seeds = [...input.set, ...input.rewritten, ...(await readOtherwise(input))];
  const graph = graphOf(input.model);
  const book = bookFacts(input.model, input.whose);
  const reached = new Set(affectedSet(input.model, graph, seeds, []).map(keyOf));
  // One that may read anything, and that ao cannot work out, keeps its value, and what reads it reads that.
  const stood = new Map<string, CellAt>();
  for (const at of graph.opaque) {
    const c = sheetOf(input.model, at.sheet)?.cells.get(at.row, at.col);
    if (c !== undefined && c.cached !== null && !reached.has(keyOf(at)) && !isWorkedOut(c, book)) stood.set(keyOf(at), at);
  }
  const affected = withItsDay(input.model, graph, seeds, graph.opaque.filter((at) => !stood.has(keyOf(at))), input.whose?.now != null);
  const own = new Set(input.set.map(keyOf));
  const anew = new Set(graph.closure(input.named ?? []).map(keyOf));
  const formula = (at: CellAt): boolean => sheetOf(input.model, at.sheet)?.cells.get(at.row, at.col)?.formula != null;
  const trustAt = await input.trusted(affected.filter((at) => formula(at) && !own.has(keyOf(at)) && !anew.has(keyOf(at))));
  const part = partOfBook(input.model, affected);
  const worked = await evaluateBook(
    input.calculator,
    input.doc,
    withoutRoom(part.model, input.blocked ?? []),
    Math.max(0, Math.round(input.deadlineMs - (performance.now() - started))),
    input.whose,
  );
  const { outcome, texts } = worked;
  const engine = `${input.calculator.engine.name} ${input.calculator.engine.version}`;
  if (!outcome.ok) {
    const blanked: Decided[] = [];
    if (input.keeps === true) return { edits: [], facts: { ran: false, why: outcome.why, detail: outcome.detail, blanked: 0 }, recalculated: affected.filter(formula), fullCalcOnLoad: input.baseFlag, outcome };
    for (const at of affected) {
      const c = sheetOf(input.model, at.sheet)?.cells.get(at.row, at.col);
      const member =
        c?.role === "spill_member" || c?.role === "array_member" || c?.role === "data_table_member";
      if (c === undefined || (c.formula === null && !member) || c.cached === null) continue;
      if (!reached.has(keyOf(at))) stood.set(keyOf(at), at);
      else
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
      stood.size > 0 || anyUncached(input.model, new Map(blanked.map((d) => [keyOf(d.cell.at), d]))),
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
      facts: { ran: false, why: outcome.why, detail: outcome.detail, blanked: blanked.length, ...stoodSaid(input.model, stood) },
      recalculated: blanked.map((d) => d.cell.at),
      fullCalcOnLoad: flag.on,
      outcome,
    };
  }
  const x: Context = {
    input,
    trustAt,
    reached,
    book,
    outcome,
    worked,
    circular: new Set(outcome.circular),
    own,
    anew,
    blocked: [],
  };
  const out = decideAll(x, affected);
  // The engine knows of no table and no joined cells: it is told which answers have no room there, and works on.
  if (x.blocked.length > 0 && round < ROUNDS)
    return recalculate({ ...input, blocked: [...(input.blocked ?? []), ...x.blocked], deadlineMs: Math.max(1, input.deadlineMs - (performance.now() - started)) }, round + 1);
  spread(x, graph, affected, part.beside, out);
  for (const [key, d] of out)
    if (d.decision.kind === "blank" && !reached.has(key) && d.cell.cached !== null && !cameOtherwise(x, d.cell.at)) {
      stood.set(key, d.cell.at);
      out.delete(key);
    }
  const decided = [...out.values()];
  const took = new Set(affected.map(keyOf));
  const laid = decided.flatMap((d) => (d.cell.formula === null && !took.has(keyOf(d.cell.at)) ? [d.cell.at] : []));
  const readers = round < ROUNDS && laid.length > 0 ? graph.closure(laid).filter((at) => formula(at) && !took.has(keyOf(at))) : [];
  if (readers.length > 0) {
    const deadlineMs = Math.max(1, input.deadlineMs - (performance.now() - started));
    return recalculate({ ...input, rewritten: [...input.rewritten, ...readers], deadlineMs }, round + 1);
  }
  const writes = decided.filter((d) => input.keeps !== true || d.decision.kind !== "blank").map(({ cell, decision: d }) => ({
    cell,
    value: d.kind === "write" ? d.value : null,
    ...(d.kind === "write" && d.over !== undefined ? { over: d.over } : {}),
  }));
  const flag = flagEdits(input, stood.size > 0 || anyUncached(input.model, out));
  return {
    edits: [...valueEdits(input.doc, input.model, writes), ...flag.edits],
    facts: {
      ...recalcFacts({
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
      ...stoodSaid(input.model, stood),
    },
    recalculated: decided.map((d) => d.cell.at),
    fullCalcOnLoad: flag.on,
    outcome,
  };
}
