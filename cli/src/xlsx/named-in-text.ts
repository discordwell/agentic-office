// The formulas that name a renamed sheet inside quoted text, such as =HYPERLINK("#Sales!A1","Sales") or an INDIRECT of
// "Sales!B2": the text is no reference, so a rename leaves it as typed, and it goes on naming the sheet by its old name.
import { tokenizeFormula } from "@agentic-office/service/core/formula";
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, quoteSheet } from "@agentic-office/types";

/** Cells named one by one; past this many the rest are counted. */
const NAMED = 4;

/** Whether quoted text starts as a place on the sheet does, `Sales!A1` or `#'Q1 plan'!`, or holds one in brackets. */
function placeIn(text: string, name: string, joined: boolean): boolean {
  const t = text.toLowerCase();
  return [`${name}!`, `'${name.replaceAll("'", "''")}'!`].some((head) => {
    const at = t.indexOf(head.toLowerCase());
    const next = t[at + head.length];
    return at >= 0 && /[#=(,:]/u.test(t[at - 1] ?? "#") && (next === undefined ? joined : /[$\p{L}\d]/u.test(next));
  });
}

function inText(formula: string, name: string): boolean {
  if (!formula.includes('"') || !formula.toLowerCase().includes(name.toLowerCase())) return false;
  const t = tokenizeFormula(formula);
  return (
    t.ok &&
    t.tokens.list.some(
      (k) =>
        k.kind === "string" &&
        placeIn(
          formula.slice(k.start + 1, k.end - 1).replaceAll('""', '"'),
          name,
          /^\s*&/u.test(formula.slice(k.end)),
        ),
    )
  );
}

/** One line for each sheet the save renamed that formulas of the saved book still name by its old name in quoted text. */
export function namedInText(after: WorkbookModel, written: readonly SheetEdit[]): string[] {
  return written.flatMap((e) => {
    const [from, to] = e.kind === "tab" ? [e.item.rename, e.item.to] : [];
    if (from === undefined || to === undefined || from.toLowerCase() === to.toLowerCase()) return [];
    const cells = after.sheets.flatMap((s) =>
      s.cells.rowNumbers().flatMap((row) =>
        s.cells
          .row(row)
          .filter((c) => c.formula !== null && inText(c.formula.stored, from))
          .map((c) => formatA1({ top: c.at.row, left: c.at.col, bottom: c.at.row, right: c.at.col }, s.name)),
      ),
    );
    if (cells.length === 0) return [];
    const one = cells.length === 1;
    const more = cells.length > NAMED ? ` and ${cells.length - NAMED} more` : "";
    return [
      `${cells.slice(0, NAMED).join(", ")}${more} still ${one ? "names" : "name"} ${from} in quoted text, which a rename leaves as typed: write ${one ? "its formula" : "their formulas"} again with ${quoteSheet(to)}`,
    ];
  });
}
