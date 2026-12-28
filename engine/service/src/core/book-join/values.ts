// What the formulas of a file made of two come to. A formula all of whose cells are as one side had them comes to what it
// came to there, and is not worked out again: that side's program knew. Only what reads changes of both is worked out.
import type { Calculator, RecalcFacts } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { diffBooks, isWithin, rowsOf, type BookDiff } from "../book-pairs/index.ts";
import { baseOf } from "./parts.ts";
import { affectedSet, askedAt, calcFlagEdit, graphOf, hasGraph, keyOf, recalculate, trustWhenAsked, valueEdits, type ValueWrite, type Whose } from "../calc/index.ts";
import { written } from "../refs/step.ts";
import type { HolderBook } from "../refs/index.ts";
import { chainDrop } from "../sheet-write/index.ts";
import { replaceParts, withoutParts } from "../opc/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { readWorkbook, rowsNotIn } from "../sml/index.ts";

/** Works out what the values of neither side tell; `today` is the day of TODAY, "2027-04-03". */
export interface Reckoning {
  readonly calculator: Calculator;
  readonly deadlineMs: number;
  readonly today: string;
  /** Whose Excel the formulas are worked out for. */
  readonly whose: Whose;
}

/** The cells of the newer file of `d` that hold another thing than in the older, or read lines that are new or gone. */
function seedsOf(d: BookDiff): CellAt[] {
  const out: CellAt[] = [];
  const all = (s: SheetModel): void => {
    for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) out.push(c.at);
  };
  for (const s of d.sheetsAdded) all(s);
  const lost: CellAt[] = d.sheetsRemoved.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map((c) => c.at)));
  for (const s of d.sheetsKept) {
    const sheet = s.now.key;
    for (const c of s.cells) {
      if (!c.followed || c.grew !== null) out.push({ sheet, ...c.is });
      if (c.now === undefined) lost.push({ sheet: s.old.key, ...c.was });
    }
    for (const x of s.strips) for (const r of s.now.cells.rowNumbers()) for (const c of s.now.cells.row(r)) if (isWithin(x.now, c.at.col)) out.push(c.at);
    for (const x of s.strips) for (const r of s.old.cells.rowNumbers()) for (const c of s.old.cells.row(r)) if (isWithin(x.old, c.at.col)) lost.push(c.at);
    for (const r of s.rowsAdded) for (const c of s.now.cells.row(r)) out.push(c.at);
    for (const r of s.rowsRemoved) for (const c of s.old.cells.row(r)) lost.push(c.at);
    for (const r of s.colsAdded.length === 0 ? [] : s.now.cells.rowNumbers()) for (const c of s.now.cells.row(r)) if (s.colsAdded.includes(c.at.col)) out.push(c.at);
    for (const r of s.colsRemoved.length === 0 ? [] : s.old.cells.rowNumbers()) for (const c of s.old.cells.row(r)) if (s.colsRemoved.includes(c.at.col)) lost.push(c.at);
    for (const { first, last } of s.map.rows.reordered) for (let r = first; r <= last; r++) for (const c of s.old.cells.row(r)) lost.push(c.at);
    for (const { first, last } of s.map.cols.reordered) for (const r of s.old.cells.rowNumbers()) for (const c of s.old.cells.row(r)) if (c.at.col >= first && c.at.col <= last) lost.push(c.at);
  }
  if (lost.length === 0) return out;
  // What read a cell that is gone, or that stands elsewhere, where it is now.
  for (const at of affectedSet(d.old, graphOf(d.old), lost)) {
    const s = d.sheets.get(at.sheet);
    const [row, col] = s === undefined ? [null, null] : [rowsOf(s.map, at.col).to(at.row), s.map.cols.to(at.col)];
    if (s !== undefined && row !== null && col !== null) out.push({ sheet: s.now.key, row, col });
  }
  return out;
}

/** A formula that comes to #REF! whatever else it reads: a cell it reads is gone, and no function of it looks for errors. */
const isBroken = ({ formula }: CellModel): boolean => formula !== null && formula.stored.includes("#REF!") && formula.functions.length === 0 && !formula.stored.includes("(");

const cellIn = (m: WorkbookModel, at: CellAt): CellModel | undefined => m.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);

/** The cell of the older file of `d` that one of the newer is. */
function before(d: BookDiff, at: CellAt): CellModel | undefined {
  for (const s of d.sheetsKept) {
    if (s.now.key !== at.sheet) continue;
    const was = baseOf(s.map, at);
    return was === null ? undefined : s.old.cells.get(was.row, was.col);
  }
  return undefined;
}

/** Whether every formula of `d`'s newer file stands where it stood in the older and says what it said there. */
const isSameByFormula = (d: BookDiff): boolean =>
  d.sheetsAdded.length + d.sheetsRemoved.length === 0 &&
  d.sheetsKept.every((s) => s.old.name === s.now.name && s.map.rows.same && s.map.cols.same && s.strips.length + s.rowsAdded.length + s.colsAdded.length + s.rowsRemoved.length + s.colsRemoved.length === 0 && s.cells.every((c) => c.grew === null && (c.followed || (c.old?.formula == null && c.now?.formula == null))) && JSON.stringify(s.old.tables.map((t) => t.range)) === JSON.stringify(s.now.tables.map((t) => t.range))) &&
  JSON.stringify(d.old.names.map((n) => [n.name, n.formula])) === JSON.stringify(d.now.names.map((n) => [n.name, n.formula]));

/** A version of the workbook in which the same cells read the same: the one whose graph is made already, if any. */
function alikeByFormula(made: WorkbookModel, others: readonly WorkbookModel[]): WorkbookModel {
  const alike = others.filter((m) => m === made || isSameByFormula(diffBooks(m, made)));
  return alike.find(hasGraph) ?? alike[0] ?? made;
}

/** The formulas that were written otherwise, though they read what they read, and lost the value they had. */
const unvalued = (d: BookDiff): CellAt[] =>
  d.sheetsKept.flatMap((s) =>
    rowsNotIn(s.now.cells, s.old.cells).flatMap((r) => (s.now.cells.same(r) === s.old.cells.same(r) ? [] : s.now.cells.row(r).flatMap((c) => (c.formula !== null && c.cached === null && before(d, c.at)?.cached != null ? [c.at] : [])))),
  );

export interface Valued {
  readonly book: HolderBook;
  /** How the formulas that read changes of both sides were worked out; null where there were none. */
  readonly recalc: RecalcFacts | null;
}

/** `made` with the value of every formula that its changes reach; `now` is the file it was made from, and that from `base`. */
export async function valued(made: HolderBook, now: HolderBook, theirs: HolderBook, base: HolderBook, reckoning: Reckoning | null): Promise<Valued> {
  const [fromNow, fromTheirs] = [diffBooks(now.model, made.model), diffBooks(theirs.model, made.model)];
  const seeds = seedsOf(fromNow);
  const bare = unvalued(fromNow);
  if (seeds.length + bare.length === 0) return { book: made, recalc: null };
  const model = alikeByFormula(made.model, [now.model, base.model]);
  const graph = graphOf(model);
  const reached = affectedSet(model, graph, seeds);
  const others = seedsOf(fromTheirs);
  const apart = new Set((others.length === 0 ? [] : affectedSet(model, graph, others)).map(keyOf));
  const known: ValueWrite[] = [];
  const rest: CellAt[] = [];
  const met = new Set(reached.map(keyOf));
  for (const at of [...reached, ...bare.filter((x) => !met.has(keyOf(x)))]) {
    const c = cellIn(made.model, at);
    if (c === undefined || (c.formula === null && c.role === "own")) continue;
    const its = apart.has(keyOf(at)) ? undefined : before(fromTheirs, at);
    if (its?.cached != null) {
      if (JSON.stringify(its.cached) !== JSON.stringify(c.cached)) known.push({ cell: c, value: its.cached });
    } else if (c.formula !== null && isBroken(c)) known.push({ cell: c, value: { kind: "error", e: "#REF!" } });
    else if (c.formula !== null) rest.push(at);
  }
  let book = known.length === 0 ? made : read(written(made, valueEdits(made.doc, made.model, known), "values"));
  let recalc: RecalcFacts | null = null;
  if (rest.length > 0) ({ book, recalc } = await worked(book, now, fromNow, rest, reckoning));
  return { book: withoutChain(now, book), recalc };
}

/** A workbook without its list of formula cells, where these are not those of `was` any more: Excel makes it anew. */
export function withoutChain(was: { readonly model: WorkbookModel }, book: HolderBook): HolderBook {
  const drop = chainDrop(book.doc, was.model, book.model);
  if (drop === null) return book;
  const r = replaceParts(book.doc, drop.edits);
  const out = r.ok ? withoutParts(r.doc, [drop.part]) : r;
  const again = out.ok ? readWorkbook(out.doc) : null;
  return out.ok && again?.ok === true ? { doc: out.doc, model: again.model } : book;
}

const read = (b: HolderBook | { readonly code: string }): HolderBook => {
  if ("code" in b) throw new Error(`the join's values do not write: ${JSON.stringify(b)}`);
  return b;
};

/** The formulas that read changes of both sides worked out; with nothing to work them out by, left with no value for Excel. */
async function worked(book: HolderBook, now: HolderBook, fromNow: BookDiff, rest: readonly CellAt[], reckoning: Reckoning | null): Promise<Valued> {
  if (reckoning === null) {
    const writes = rest.flatMap((at) => { const cell = cellIn(book.model, at); return cell === undefined ? [] : [{ cell, value: null }]; });
    const flag = calcFlagEdit(book.doc, true);
    return { book: read(written(book, [...valueEdits(book.doc, book.model, writes), ...(flag === null ? [] : [flag])], "values")), recalc: null };
  }
  const { calculator, deadlineMs, today, whose } = reckoning;
  const anew = new Set(rest.map(keyOf));
  const recalc = await recalculate({
    doc: book.doc,
    model: book.model,
    set: rest,
    rewritten: [],
    trusted: askedAt(trustWhenAsked(now.doc, now.model, calculator, () => deadlineMs, whose), (at) => (anew.has(keyOf(at)) ? null : (before(fromNow, at)?.at ?? null))),
    baseFlag: now.model.calc.fullCalcOnLoad,
    calculator,
    whose,
    deadlineMs,
    today,
  });
  return { book: read(written(book, recalc.edits, "values")), recalc: recalc.facts };
}
