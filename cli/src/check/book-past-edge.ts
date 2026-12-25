// A sheet that prints one column alone, notes as a rule, which is wider than its paper: no page takes up the rest of a
// column, so what a line holds past the paper's edge is printed nowhere. Told where the narrowest of the three programs'
// columns (book-laid.ts) and a text in it both pass the edge itself, its margin not counted.
import { columnPoints, DIGIT_PX, NARROW_DIGIT_PX, textPoints, toMargin, toPaperEdge } from "@agentic-office/service/core/printing";
import { columnLetters } from "@agentic-office/types";
import type { Cure } from "./book-cure.ts";
import { both, type Laid } from "./book-laid.ts";

const PT_PER_PX = 0.75;

/** The letter of the one column that a sheet prints, where it and a line in it pass the paper's edge; null otherwise. */
export function pastEdge(l: Laid): string | null {
  const { model, sheet, mac } = l;
  const [page] = mac.across;
  if (page === undefined || page.first !== page.last || sheet.print.fitWidth || sheet.print.page.wide !== null || !both(l, (e) => e.across.length === 1)) return null;
  const edge = toPaperEdge(sheet);
  if (columnPoints(sheet, page.first, NARROW_DIGIT_PX) <= edge) return null;
  const long = sheet.cells.rowNumbers().some((r) => {
    const c = sheet.cells.get(r, page.first);
    return c?.input.kind === "text" && c.input.s.split("\n").some((line) => textPoints(model, c, line) > edge);
  });
  return long ? columnLetters(page.first) : null;
}

/** A column's width goes by steps of this many digits. */
const STEP = 5;

/**
 * What puts that column's lines on the paper: a width that ends at the margin, its texts wrapped in it. A sheet of one
 * column set to one page is shrunk to it in Excel and printed as it is, cut, in LibreOffice.
 */
export function narrower({ sheet }: Laid, column: string): Cure {
  const digits = Math.floor(toMargin(sheet) / (DIGIT_PX * PT_PER_PX) / STEP) * STEP;
  const first: Cure["first"] = (of) => [`make column ${column} ${digits} wide${of === null ? "" : ` in ${of}`} with the text wrapped and no height set on its rows`];
  return { sheet, turned: false, whole: false, asIs: true, from: sheet.print, first };
}
