// The print set-up a batch's format ops set, written after its widths and panes: each sheet's fit and orientation in
// its own part, and its repeated rows and columns as its Print_Titles name in the workbook part.
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { replaceParts } from "../../core/opc/index.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import type { SheetLayoutPlan } from "../../core/sheet-ops/layout.ts";
import { printEdits, type PrintAsk } from "../../core/sheet-write/print.ts";
import { readWorkbook, type PrintFacts } from "../../core/sml/index.ts";

type Failed = { readonly reason: RefusalReason; readonly index: number | null };
const fault = (id: string): Failed => ({
  reason: { code: "core_fault", guard: "post_write_check", id },
  index: null,
});

/** How a sheet prints, as a receipt states it: its repeated rows "1" or "1:3", one page wide, landscape. */
export function printFact(p: PrintFacts): {
  rows: string | null;
  fitWidth: boolean;
  landscape: boolean;
} {
  const r = p.titleRows;
  const rows = r === null ? null : r.first === r.last ? String(r.first) : `${r.first}:${r.last}`;
  return { rows, fitWidth: p.fitWidth, landscape: p.landscape };
}

/** The draft with every plan's print set-up written, and the parts that changed. */
export function printWritten(
  book: SheetDraft,
  plans: readonly SheetLayoutPlan[],
): { readonly after: SheetDraft; readonly parts: readonly PartName[] } | Failed {
  const asks = plans.flatMap((p): PrintAsk[] => {
    const index = book.model.sheets.findIndex((s) => s.key === p.sheet);
    const sheet = book.model.sheets[index];
    return p.print === undefined || sheet === undefined ? [] : [{ sheet, index, to: p.print.to }];
  });
  if (asks.length === 0) return { after: book, parts: [] };
  const titled = asks.filter(
    (a) =>
      JSON.stringify(a.to.titleRows) !== JSON.stringify(a.sheet.print.titleRows) ||
      JSON.stringify(a.to.titleCols) !== JSON.stringify(a.sheet.print.titleCols),
  );
  const edits = printEdits(book.doc, book.model, asks, titled);
  const r = replaceParts(book.doc, edits);
  if (!r.ok) return fault(`print_write: ${r.refusal.reason}: ${r.refusal.detail}`);
  const read = readWorkbook(r.doc);
  if (!read.ok) return fault(`reread: ${read.refusal.reason}: ${read.refusal.detail}`);
  return { after: { doc: r.doc, model: read.model }, parts: edits.map((e) => e.part) };
}
