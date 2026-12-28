// A workbook with the cells that count by the day worked out for the moment and the country given: what holds TODAY or
// NOW, and what reads it. Any other cell, and one ao cannot work out, stands as the file stores it.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import { replaceParts } from "../opc/index.ts";
import { readWorkbook, type WorkbookModel } from "../sml/index.ts";
import { formulaCells } from "./cells.ts";
import { recalculate } from "./recalc.ts";
import type { Whose } from "./region.ts";
import { trustWhenAsked } from "./trust.ts";

const BY_THE_DAY: ReadonlySet<string> = new Set(["TODAY", "NOW"]);

export async function bookAsOf(
  book: { readonly doc: OpenDocument; readonly model: WorkbookModel },
  whose: Whose,
  calculator: Calculator,
  deadlineMs: number,
): Promise<{ readonly doc: OpenDocument; readonly model: WorkbookModel }> {
  const { doc, model } = book;
  const seeds = formulaCells(model).filter((c) => c.formula?.functions.some((f) => BY_THE_DAY.has(f))).map((c) => c.at);
  if (seeds.length === 0) return book;
  const { edits } = await recalculate({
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
  return valued.ok && read?.ok === true ? { doc: valued.doc, model: read.model } : book;
}
