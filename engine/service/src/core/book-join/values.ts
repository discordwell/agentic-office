// What the formulas of a file made of two come to. A formula all of whose cells are as one side had them comes to what it
// came to there, and is not worked out again: that side's program knew. Only what reads changes of both is worked out.
import type { Calculator } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { diffBooks, type BookDiff } from "../book-pairs/index.ts";
import { affectedSet, allCells, calcFlagEdit, checkAtOpen, graphOf, hasGraph, keyOf, recalculate, valueEdits, type ValueWrite } from "../calc/index.ts";
import { written } from "../refs/step.ts";
import type { HolderBook } from "../refs/index.ts";
import { excerptOf } from "./excerpt.ts";
import { chainDrop } from "../sheet-write/index.ts";
import { replaceParts, withoutParts } from "../opc/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { readWorkbook } from "../sml/index.ts";

/** Works out what the values of neither side tell; `today` is the day of TODAY, "2027-04-03". */
export interface Reckoning {
  readonly calculator: Calculator;
  readonly deadlineMs: number;
  readonly today: string;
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
    for (const c of s.cells) if (!c.followed) out.push({ sheet, ...c.is });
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
    const [row, col] = [s?.map.rows.to(at.row) ?? null, s?.map.cols.to(at.col) ?? null];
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
    const [row, col] = [s.map.rows.from(at.row), s.map.cols.from(at.col)];
    return row === null || col === null ? undefined : s.old.cells.get(row, col);
  }
  return undefined;
}

/** Whether every formula of `d`'s newer file stands where it stood in the older and says what it said there. */
const isSameByFormula = (d: BookDiff): boolean =>
  d.sheetsAdded.length + d.sheetsRemoved.length === 0 &&
  d.sheetsKept.every((s) => s.old.name === s.now.name && s.map.rows.same && s.map.cols.same && s.cells.every((c) => c.grew === null && (c.followed || (c.old?.formula == null && c.now?.formula == null))) && JSON.stringify(s.old.tables.map((t) => t.range)) === JSON.stringify(s.now.tables.map((t) => t.range))) &&
  JSON.stringify(d.old.names.map((n) => [n.name, n.formula])) === JSON.stringify(d.now.names.map((n) => [n.name, n.formula]));

/** A version of the workbook in which the same cells read the same: the one whose graph is made already, if any. */
function alikeByFormula(made: WorkbookModel, others: readonly WorkbookModel[]): WorkbookModel {
  const alike = others.filter((m) => m === made || isSameByFormula(diffBooks(m, made)));
  return alike.find(hasGraph) ?? alike[0] ?? made;
}

/** `made` with the value of every formula that its changes reach; `now` is the file it was made from, and that from `base`. */
export async function valued(made: HolderBook, now: HolderBook, theirs: HolderBook, base: HolderBook, reckoning: Reckoning | null): Promise<HolderBook> {
  const [fromNow, fromTheirs] = [diffBooks(now.model, made.model), diffBooks(theirs.model, made.model)];
  const seeds = seedsOf(fromNow);
  if (seeds.length === 0) return made;
  const model = alikeByFormula(made.model, [now.model, base.model]);
  const graph = graphOf(model);
  const reached = affectedSet(model, graph, seeds);
  const others = seedsOf(fromTheirs);
  const apart = new Set((others.length === 0 ? [] : affectedSet(model, graph, others)).map(keyOf));
  const known: ValueWrite[] = [];
  const rest: CellAt[] = [];
  for (const at of reached) {
    const c = cellIn(made.model, at);
    if (c === undefined || (c.formula === null && c.role === "own")) continue;
    const its = apart.has(keyOf(at)) ? undefined : before(fromTheirs, at);
    if (its?.cached != null) {
      if (JSON.stringify(its.cached) !== JSON.stringify(c.cached)) known.push({ cell: c, value: its.cached });
    } else if (c.formula !== null && isBroken(c)) known.push({ cell: c, value: { kind: "error", e: "#REF!" } });
    else if (c.formula !== null) rest.push(at);
  }
  let book = known.length === 0 ? made : read(written(made, valueEdits(made.doc, made.model, known), "values"));
  if (rest.length > 0) book = await worked(book, now, fromNow, rest, reckoning, [now.model, base.model]);
  const drop = chainDrop(book.doc, now.model, book.model);
  if (drop === null) return book;
  const r = replaceParts(book.doc, drop.edits);
  const out = r.ok ? withoutParts(r.doc, [drop.part]) : r;
  if (!out.ok) return book;
  const again = readWorkbook(out.doc);
  return again.ok ? { doc: out.doc, model: again.model } : book;
}

const read = (b: HolderBook | { readonly code: string }): HolderBook => {
  if ("code" in b) throw new Error(`the join's values do not write: ${JSON.stringify(b)}`);
  return b;
};

/** The formulas that read changes of both sides worked out; with nothing to work them out by, left with no value for Excel. */
async function worked(book: HolderBook, now: HolderBook, fromNow: BookDiff, rest: readonly CellAt[], reckoning: Reckoning | null, others: readonly WorkbookModel[]): Promise<HolderBook> {
  if (reckoning === null) {
    const writes = rest.flatMap((at) => { const cell = cellIn(book.model, at); return cell === undefined ? [] : [{ cell, value: null }]; });
    const flag = calcFlagEdit(book.doc, true);
    return read(written(book, [...valueEdits(book.doc, book.model, writes), ...(flag === null ? [] : [flag])], "values"));
  }
  const { calculator, deadlineMs, today } = reckoning;
  const anew = new Set(rest.map(keyOf));
  const few = excerptOf(book.model, rest, graphOf(alikeByFormula(book.model, others)));
  if (few !== null) {
    // What reads them is among them; whether another formula waits for a value is asked of the whole.
    const waits = (): boolean => { for (const c of allCells(book.model)) if (c.formula !== null && c.cached === null && !anew.has(keyOf(c.at))) return true; return false; };
    const recalc = await recalculate({ doc: book.doc, model: few, set: rest, rewritten: [], trustAt: () => undefined, baseFlag: now.model.calc.fullCalcOnLoad || waits(), calculator, deadlineMs, today });
    return read(written(book, recalc.edits, "values"));
  }
  const open = await checkAtOpen(now.doc, now.model, calculator, deadlineMs);
  const recalc = await recalculate({
    doc: book.doc,
    model: book.model,
    set: rest,
    rewritten: [],
    trustAt: (at) => {
      const was = anew.has(keyOf(at)) ? undefined : before(fromNow, at);
      return was === undefined ? undefined : open.trust.get(keyOf(was.at));
    },
    baseFlag: now.model.calc.fullCalcOnLoad,
    calculator,
    deadlineMs,
    today,
  });
  return read(written(book, recalc.edits, "values"));
}
