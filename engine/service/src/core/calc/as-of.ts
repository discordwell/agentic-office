// A workbook with the cells that count by the day worked out for the moment and the country given: what holds TODAY or
// NOW, and what reads it. Any other cell, and one ao cannot work out, stands as the file stores it.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import { replaceParts } from "../opc/index.ts";
import { readWorkbook, type WorkbookModel } from "../sml/index.ts";
import { formulaCells } from "./cells.ts";
import { addressOf } from "./facts.ts";
import { recalculate } from "./recalc.ts";
import type { Whose } from "./region.ts";
import { trustWhenAsked } from "./trust.ts";

const BY_THE_DAY: ReadonlySet<string> = new Set(["TODAY", "NOW"]);

interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
export interface AsOf {
  readonly book: Book;
  /** The cells that count by the day and keep the value of the day the file was worked out, "Hires!B7", each with why. */
  readonly older: ReadonlyMap<string, { readonly code: string; readonly why: string }>;
}

export async function bookAsOf(book: Book, whose: Whose, calculator: Calculator, deadlineMs: number): Promise<AsOf> {
  const { doc, model } = book;
  const seeds = formulaCells(model).filter((c) => c.formula?.functions.some((f) => BY_THE_DAY.has(f))).map((c) => c.at);
  if (seeds.length === 0) return { book, older: new Map() };
  const { edits, facts, recalculated } = await recalculate({
    doc,
    model,
    set: [],
    rewritten: seeds,
    trusted: trustWhenAsked(doc, model, calculator, () => deadlineMs, whose),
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
  return { book: valued.ok && read?.ok === true ? { doc: valued.doc, model: read.model } : book, older };
}
