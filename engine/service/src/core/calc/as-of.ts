// A workbook worked out for the moment and the country given, with nothing else of it changed: the cells that count by the
// day, which hold TODAY or NOW, and what reads them; or every formula. One ao cannot work out stands as the file stores it.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { packAhead, replaceParts } from "../opc/index.ts";
import { readWorkbook, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { cellsWithout, formulaCells } from "./cells.ts";
import { addressOf } from "./facts.ts";
import { nameOf } from "./named.ts";
import { cellsByTheDay } from "./spelled-names.ts";
import { recalculate } from "./recalc.ts";
import type { Whose } from "./region.ts";
import { AMERICAN } from "./region.ts";
import { trustWhenAsked, type TrustAsk } from "./trust.ts";

interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
export interface AsOf {
  readonly book: Book;
  /** The cells asked for that keep the value the file has, "Hires!B7", each with why. */
  readonly older: ReadonlyMap<string, { readonly code: string; readonly why: string }>;
  /** Those with another value than before. */
  readonly changed: readonly CellAt[];
}
/** What is worked out: the cells that count by the day, those the file has no value for, those that read other workbooks, or every formula. */
export type AsOfWhat = "day" | "missing" | "links" | "all";

const isExternal = (r: { readonly kind: string }): boolean => r.kind === "external";
/** Which formulas are worked out, one by one. */
export type AsOfWhich = (c: CellModel, model: WorkbookModel) => boolean;

const readsOthers: AsOfWhich = (c, model) =>
  c.cached === null || c.formula?.refs.some((r) => isExternal(r) || (r.kind === "name" && nameOf(model, r.name, r.sheet ?? c.at.sheet)?.refs.some(isExternal) === true)) === true;

const ASKED: Record<AsOfWhat, (model: WorkbookModel) => readonly CellModel[]> = {
  day: cellsByTheDay,
  missing: cellsWithout,
  links: (model) => formulaCells(model).filter((c) => readsOthers(c, model)),
  all: formulaCells,
};

/** The trust of formulas in a file whose values the Excel of one country or of another made. */
const eitherOf = (one: TrustAsk, other: TrustAsk): TrustAsk => async (cells) => {
  const here = await one(cells);
  const there = await other(cells.filter((at) => here(at) === "disagrees"));
  return Object.assign((at: CellAt) => (here(at) === "disagrees" && there(at) === "agrees" ? "agrees" : here(at)), { ...(here.engine === undefined ? {} : { engine: here.engine }), ...(here.isUnstored === undefined ? {} : { isUnstored: here.isUnstored }) });
};

/**
 * `what`: these, or the formulas at some cells. `was`: the workbook whose values are held against what is worked out here, where that has changed since. `fresh`: the
 * formulas that read another thing now than the ones that the file has values of, which say nothing of them.
 */
export async function bookAsOf(book: Book, whose: Whose, calculator: Calculator, deadlineMs: number, what: AsOfWhat | readonly CellAt[] = "day", was: Book = book, fresh?: AsOfWhich): Promise<AsOf> {
  const { doc, model } = book;
  const started = performance.now();
  const left = (): number => Math.max(1, deadlineMs - (performance.now() - started));
  const seeds = typeof what === "string" ? ASKED[what](model).map((c) => c.at) : what;
  if (seeds.length === 0) return { book, older: new Map(), changed: [] };
  // The engine works beside this thread: so does the packing of what was written before.
  void packAhead(doc);
  const asked = trustWhenAsked(was.doc, was.model, calculator, left, whose);
  const news = new Set(fresh === undefined ? [] : formulaCells(model).filter((c) => fresh(c, model)).map((c) => addressOf(model, c.at)));
  const own: TrustAsk = news.size === 0 ? asked : async (cells) => {
    const of = await asked(cells.filter((at) => !news.has(addressOf(model, at))));
    return Object.assign((at: CellAt) => (news.has(addressOf(model, at)) ? "agrees" as const : of(at)), of);
  };
  const { edits, facts, recalculated } = await recalculate({
    doc,
    model,
    set: [],
    rewritten: seeds,
    trusted: what === "all" && whose.region !== null ? eitherOf(own, trustWhenAsked(was.doc, was.model, calculator, left, AMERICAN)) : own,
    baseFlag: model.calc.fullCalcOnLoad,
    calculator,
    whose,
    deadlineMs,
    today: "",
    keeps: true,
  });
  const valued = replaceParts(doc, edits);
  const read = valued.ok ? readWorkbook(valued.doc) : null;
  const older = new Map<string, { readonly code: string; readonly why: string }>();
  if (facts.ran) for (const n of facts.notComputed) older.set(n.at, { code: n.why, why: n.detail });
  else for (const at of recalculated) older.set(addressOf(model, at), { code: facts.why, why: facts.detail });
  return valued.ok && read?.ok === true ? { book: { doc: valued.doc, model: read.model }, older, changed: recalculated } : { book, older, changed: [] };
}
