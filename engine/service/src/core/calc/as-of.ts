// A workbook worked out for the moment and the country given, with nothing else of it changed: the cells that count by the
// day, which hold TODAY or NOW, and what reads them; or every formula. One ao cannot work out stands as the file stores it.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { replaceParts } from "../opc/index.ts";
import { readWorkbook, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { cellsCalling, cellsWithout, formulaCells } from "./cells.ts";
import { addressOf } from "./facts.ts";
import { recalculate } from "./recalc.ts";
import type { Whose } from "./region.ts";
import { AMERICAN } from "./region.ts";
import { trustWhenAsked, type TrustAsk } from "./trust.ts";

const BY_THE_DAY: ReadonlySet<string> = new Set(["TODAY", "NOW"]);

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
/** What is worked out: the cells that count by the day, those the file has no value for, or every formula. */
export type AsOfWhat = "day" | "missing" | "all";

const ASKED: Record<AsOfWhat, (model: WorkbookModel) => readonly CellModel[]> = {
  day: (model) => cellsCalling(model, "by the day", BY_THE_DAY),
  missing: cellsWithout,
  all: formulaCells,
};

/** The trust of formulas in a file whose values the Excel of one country or of another made. */
const eitherOf = (one: TrustAsk, other: TrustAsk): TrustAsk => async (cells) => {
  const here = await one(cells);
  const there = await other(cells.filter((at) => here(at) === "disagrees"));
  return Object.assign((at: CellAt) => (here(at) === "disagrees" && there(at) === "agrees" ? "agrees" : here(at)), { ...(here.engine === undefined ? {} : { engine: here.engine }), ...(here.isUnstored === undefined ? {} : { isUnstored: here.isUnstored }) });
};

export async function bookAsOf(book: Book, whose: Whose, calculator: Calculator, deadlineMs: number, what: AsOfWhat = "day"): Promise<AsOf> {
  const { doc, model } = book;
  const started = performance.now();
  const left = (): number => Math.max(1, deadlineMs - (performance.now() - started));
  const seeds = ASKED[what](model).map((c) => c.at);
  if (seeds.length === 0) return { book, older: new Map(), changed: [] };
  const own = trustWhenAsked(doc, model, calculator, left, whose);
  const { edits, facts, recalculated } = await recalculate({
    doc,
    model,
    set: [],
    rewritten: seeds,
    trusted: what === "all" && whose.region !== null ? eitherOf(own, trustWhenAsked(doc, model, calculator, left, AMERICAN)) : own,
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
