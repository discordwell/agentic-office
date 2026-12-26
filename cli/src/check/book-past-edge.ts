// A column, of notes as a rule, that is wider than its paper and so has pages of its own: no page takes up the rest of a
// column, so what a line holds past the paper's edge is printed nowhere. Told where the narrowest of the three programs'
// columns (book-laid.ts) and a text in it both pass the edge itself, its margin not counted.
import { columnPoints, DIGIT_PX, NARROW_DIGIT_PX, textPoints, toMargin, toPaperEdge, type PrintEstimate } from "@agentic-office/service/core/printing";
import { columnLetters } from "@agentic-office/types";
import type { Cure } from "./book-cure.ts";
import type { Laid } from "./book-laid.ts";

const PT_PER_PX = 0.75;

/** The letter of the first column that a sheet prints on pages of its own, where it and a line in it pass the paper's edge; null for none. */
export function pastEdge({ model, sheet, mac, office }: Laid): string | null {
  if (sheet.print.fitWidth || sheet.print.page.wide !== null) return null;
  const edge = toPaperEdge(sheet);
  const isAlone = (e: PrintEstimate, col: number): boolean => e.across.some((p) => p.first === col && p.last === col);
  const past = mac.across.find(({ first: col }) => {
    if (!isAlone(mac, col) || !isAlone(office, col) || columnPoints(sheet, col, NARROW_DIGIT_PX) <= edge) return false;
    return sheet.cells.rowNumbers().some((r) => {
      const c = sheet.cells.get(r, col);
      return c?.input.kind === "text" && c.input.s.split("\n").some((line) => textPoints(model, c, line) > edge);
    });
  });
  return past === undefined ? null : columnLetters(past.first);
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
