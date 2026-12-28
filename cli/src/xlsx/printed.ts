// What a workbook's look says of a sheet's printed pages: pages that hold no value, only formats, a table's empty rows
// or formulas that show nothing, and a sheet of more than twenty pages, a working sheet's or a whole table's length
// rather than a report's. Each note names the sheet and its pages and gives the lines of the folder that fix it: the
// rows or columns that print those pages deleted in its sheet file, which ends a table there at its used rows, the
// sheet hidden in book.md where it is a working sheet, and where rows are still to come, the print area on its line
// there that ends at the last page with a value. Pages with no value or formula on them are not drawn, as LibreOffice
// leaves them out, and the note says so; a look at one range says it of that range's pages.
import { emptyPages, printPagesOf, type EmptyPages } from "@agentic-office/service/core/printing";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { filledLines } from "@agentic-office/service/ao/xlsx";
import { columnLetters } from "@agentic-office/types";
import { spans } from "../limit.ts";
import { sheetPath } from "@agentic-office/service/folder/xlsx";

/** More pages than this is long for a sheet a person reads on paper. */
const MANY = 20;

const pagesText = (pages: readonly number[]): string =>
  spans(pages).replaceAll("-", " to ").replaceAll(",", ", ");

/** Why a page is left out, and that the drawings after it are numbered without it. */
function leftOut(e: EmptyPages): string {
  const later = Array.from({ length: e.total }, (_, i) => i + 1).some(
    (n) => n > (e.undrawn[0] ?? n) && !e.undrawn.includes(n),
  );
  const numbers = later ? " (these are Excel's page numbers: the drawings after them are numbered lower)" : "";
  return `as LibreOffice leaves out a page with no value or formula on it${numbers}`;
}

/** Which of the pages that hold no value the look leaves out of its drawing, and why: "" for none. */
function undrawnText(e: EmptyPages): string {
  if (e.undrawn.length === 0) return "";
  const which =
    e.undrawn.length === e.empty.length
      ? `, ${e.empty.length === 1 ? "not drawn here" : "none of them drawn here"}`
      : `; ${e.undrawn.length === 1 ? "page" : "pages"} ${pagesText(e.undrawn)} not drawn here`;
  return `${which}, ${leftOut(e)}`;
}

/** The pages of one range that a look at it leaves out, `model` having the range as its print area; null for none. */
export function rangeNote(model: WorkbookModel, sheet: SheetModel, range: string): string | null {
  const e = emptyPages(model, sheet);
  if (e.undrawn.length === 0) return null;
  const pages = `${range} takes ${e.total} ${e.total === 1 ? "page" : "pages"}`;
  // Where it leaves out every page, LibreOffice draws one all the same, with nothing on it.
  if (e.undrawn.length === e.total)
    return `${pages}, ${e.total === 1 ? "not drawn here" : "none of them drawn here"}, ${leftOut(e)}: the page drawn is an empty one.`;
  const which = e.undrawn.length === 1 ? `page ${pagesText(e.undrawn)} is` : `pages ${pagesText(e.undrawn)} are`;
  return `${pages}, and ${which} not drawn here, ${leftOut(e)}.`;
}

/**
 * The way out of the pages across that a long text makes, which the sheet's print line gives: its lines, for which the
 * sheet one page wide does too, or its wrap. No column holds what prints those pages, so none is there to delete.
 */
function spilled(model: WorkbookModel, sheet: SheetModel, e: EmptyPages): string[] {
  if (e.spill === null || e.empty.length === 0) return [];
  const way =
    printPagesOf(model, sheet).split === undefined
      ? "wrap it as its print line above says"
      : "cut it into lines as its print line above says, or write ` · one page wide` on the sheet's line in book.md";
  const at = `${columnLetters(e.spill.at.col)}${e.spill.at.row}`;
  return [
    `the pages past column ${columnLetters(e.spill.within)} are there for ${at}'s text, which runs to column ${columnLetters(e.spill.to)}: ${way}`,
  ];
}

/**
 * The look's note on a sheet's printed pages, or null when every page holds a value and it prints 20 or fewer; `whole`
 * for a look that draws them all, and says which it leaves out.
 */
export function printedNote(model: WorkbookModel, sheet: SheetModel, whole: boolean): string | null {
  const e = emptyPages(model, sheet);
  const many = e.total > MANY;
  if (e.empty.length === 0 && !many) return null;
  const head = `sheet ${JSON.stringify(sheet.name)} prints ${e.total} pages${many ? `, more than ${MANY}` : ""}`;
  const which =
    e.empty.length === e.total
      ? "none of them holds a value"
      : e.empty.length === 1
        ? `page ${pagesText(e.empty)} holds no value`
        : `pages ${pagesText(e.empty)} hold no value`;
  const blank =
    e.empty.length === 0
      ? ""
      : `; ${which}, only formats, a table's empty rows or formulas that show nothing${whole ? undrawnText(e) : ""}`;
  const cuts = [
    ...e.rows.map((b) => `\`delete rows ${b.first} to ${b.last}\``),
    ...e.cols.map(
      (b) => `\`delete columns ${columnLetters(b.first)} to ${columnLetters(b.last)}\``,
    ),
  ];
  const cut =
    cuts.length === 0
      ? []
      : [
          `if nothing in them is needed, ${cuts.join(" and ")} in ${sheetPath(sheet.name)} takes out what prints those pages, and a table there ends at its used rows`,
        ];
  const fixes = [
    ...spilled(model, sheet, e),
    ...cut,
    ...filledLines(model, sheet, "if rows are still to come"),
    "if it is a working sheet, ` · hidden` on its line in book.md keeps it from print",
    ...(many ? ["else move the cells a reader does not need to a hidden sheet of their own"] : []),
  ];
  return `${head}${blank}: ${fixes.join("; ")}.`;
}
