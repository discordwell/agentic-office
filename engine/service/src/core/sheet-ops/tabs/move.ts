// move_sheet: the <sheet> placed after another, or first, with every localSheetId, activeTab and firstSheet that
// counts sheets by position, and app.xml's titles. No reference names a sheet by its place except a 3D one,
// Jan:Dec!B5, whose set of sheets is every sheet between its ends: a move that changes that set refuses
// (three_d_reference), since the formula would read other sheets than it did.
import type { RefusalReason } from "@agentic-office/contracts";
import type { SheetKey } from "@agentic-office/types";
import { shownFormula, tokenizeFormula } from "../../formula/index.ts";
import { formulaSites } from "../../refs/parts/table-columns.ts";
import { written } from "../../refs/step.ts";
import type { SheetModel, WorkbookModel } from "../../sml/index.ts";
import type { SheetDraft } from "../types.ts";
import { movedBook, movedOrder } from "./book.ts";
import { factOf, tabSheet, type TabCall, type TabEditOp, type TabStep } from "./step.ts";

type Move = Extract<TabEditOp, { readonly op: "move_sheet" }>;

/** The keys of the sheets from `first` to `last` in a tab order, by name without case; null when one is not there. */
function span(order: readonly SheetModel[], first: string, last: string): string | null {
  const at = (name: string): number =>
    order.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
  const [a, b] = [at(first), at(last)];
  if (a < 0 || b < 0) return null;
  return order
    .slice(Math.min(a, b), Math.max(a, b) + 1)
    .map((s) => String(s.key))
    .sort()
    .join(",");
}

/** Each formula with a 3D reference whose set of sheets the new tab order changes. */
function threeDChanged(model: WorkbookModel, order: readonly SheetModel[]): string[] {
  const out: string[] = [];
  for (const site of formulaSites(model)) {
    const t = tokenizeFormula(site.text.replace(/^=/u, ""));
    if (!t.ok) continue;
    const changed = t.tokens.list.some((k) => {
      const p = k.kind === "ref" ? k.prefix : null;
      if (p === null || p.book !== null || p.first === null || p.last === null) return false;
      return span(model.sheets, p.first, p.last) !== span(order, p.first, p.last);
    });
    if (changed) out.push(`${site.at}: =${shownFormula(site.text)}`);
  }
  return out;
}

export function moveStep(book: SheetDraft, op: Move, call: TabCall): TabStep | RefusalReason {
  const sheet = tabSheet(book, op.sheet);
  if ("code" in sheet) return sheet;
  const after: SheetKey | null = op.after;
  if (after !== null && !book.model.sheets.some((s) => s.key === after))
    return {
      code: "sheet_not_found",
      sheet: String(after),
      candidates: book.model.sheets.map((s) => s.name),
    };
  const order = movedOrder(book.model, sheet.key, after);
  if (after === sheet.key || order.every((s, i) => s.key === book.model.sheets[i]?.key))
    return { code: "no_change", index: call.index, why: "already_formatted" };
  const three = threeDChanged(book.model, order);
  if (three.length > 0) return { code: "three_d_reference", op: call.index, formulas: three };
  const edits = movedBook(book.doc, book.model, order, sheet.key);
  const next = written(book, edits, "move_sheet");
  if ("code" in next) return next;
  const place =
    after === null ? "to the first tab" : `after ${order[order.indexOf(sheet) - 1]?.name ?? ""}`;
  return {
    book: next,
    parts: edits.map((e) => e.part),
    fact: factOf(call.id, `${sheet.name} moved ${place}`, null, []),
    rename: null,
    removed: null,
  };
}
