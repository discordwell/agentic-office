// rename_sheet: a name by the new-sheet rules of sheets.ts, where a change of case alone is allowed; then every
// formula, name, rule, table formula, hyperlink, chart series and textlink that names the sheet, through the holders,
// and the <sheet name> and app.xml's titles. A kept part no holder rewrites that reads the sheet refuses it
// (kept_part_refers), as a formula the tokenizer cannot read on the sheet or naming it does.
import type { RefusalReason } from "@agentic-office/contracts";
import { written } from "../../refs/step.ts";
import type { SheetRename } from "../../refs/index.ts";
import { freeName, nameWhy } from "../sheets.ts";
import type { SheetDraft } from "../types.ts";
import { renamedBook } from "./book.ts";
import { factOf, rewritten, tabSheet, type TabCall, type TabEditOp, type TabStep } from "./step.ts";

type Rename = Extract<TabEditOp, { readonly op: "rename_sheet" }>;

export function renameStep(book: SheetDraft, op: Rename, call: TabCall): TabStep | RefusalReason {
  const sheet = tabSheet(book, op.sheet);
  if ("code" in sheet) return sheet;
  if (op.to === sheet.name) return { code: "no_change", index: call.index, why: "same_text" };
  const why = nameWhy(book.model, op.to);
  const caseOnly = op.to.toLowerCase() === sheet.name.toLowerCase();
  if (why !== null && !(why === "taken" && caseOnly))
    return { code: "sheet_name_invalid", name: op.to, why, free: freeName(book.model, op.to) };
  const c: SheetRename = {
    kind: "rename",
    op: call.id,
    index: call.index,
    sheet: sheet.key,
    from: sheet.name,
    to: op.to,
  };
  const rw = rewritten(book, c);
  if ("code" in rw) return rw;
  const refs = written(book, rw.edits, "rename_refs");
  if ("code" in refs) return refs;
  const named = renamedBook(refs.doc, refs.model, sheet.key, op.to);
  const next = written(refs, named, "rename_sheet");
  if ("code" in next) return next;
  return {
    book: next,
    parts: [...rw.edits, ...named].map((e) => e.part),
    fact: factOf(call.id, `${sheet.name} renamed ${op.to}`, rw, []),
    rename: { sheet: sheet.key, from: sheet.name, to: op.to, op: call.id },
    removed: null,
  };
}
