// What a workbook's look says of a sheet's printed pages: pages that hold no value, only formats, a table's empty rows
// or formulas that show nothing, and a sheet of more than twenty pages, a working sheet's or a whole table's length
// rather than a report's. Each note names the sheet and its pages and gives the lines of the folder that fix it: the
// rows or columns that print those pages deleted in its sheet file, which ends a table there at its used rows, and the
// sheet hidden in book.md where it is a working sheet. The folder has no line that sets a print area.
import { emptyPages } from "@agentic-office/service/core/printing";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { spans } from "../limit.ts";
import { sheetPath } from "./layout.ts";

/** More pages than this is long for a sheet a person reads on paper. */
const MANY = 20;

const pagesText = (pages: readonly number[]): string =>
  spans(pages).replaceAll("-", " to ").replaceAll(",", ", ");

/** The look's note on a sheet's printed pages, or null when every page holds a value and it prints 20 or fewer. */
export function printedNote(model: WorkbookModel, sheet: SheetModel): string | null {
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
      : `; ${which}, only formats, a table's empty rows or formulas that show nothing`;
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
    ...cut,
    "if it is a working sheet, ` · hidden` on its line in book.md keeps it from print",
    ...(many ? ["else move the cells a reader does not need to a hidden sheet of their own"] : []),
  ];
  return `${head}${blank}: ${fixes.join("; ")}.`;
}
