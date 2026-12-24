// A sheet that prints one column alone, notes as a rule, which is wider than its paper: no page takes up the rest of a
// column, so what a line holds past the paper's edge is printed nowhere. Told where the narrowest of the three programs'
// columns (book-laid.ts) and a text in it both pass the edge itself, its margin not counted.
import { columnPoints, NARROW_DIGIT_PX, textPoints, toPaperEdge } from "@agentic-office/service/core/printing";
import { columnLetters, type CellAt } from "@agentic-office/types";
import { both, type Laid } from "./book-laid.ts";

/** The share of its column that a line may take before a program that draws the letters wider cuts its end off. */
const BRIM = 0.93;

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

/** The cells of that one column with a line that all but fills it and does not wrap: no set-up of the page shows its end everywhere. */
export function brimful({ model, sheet, mac }: Laid): readonly CellAt[] {
  const col = mac.across[0]?.first ?? 1;
  const most = columnPoints(sheet, col, NARROW_DIGIT_PX) * BRIM;
  return sheet.cells.rowNumbers().flatMap((r) => {
    const c = sheet.cells.get(r, col);
    const held = c?.input.kind !== "text" || model.styles.classOf(c.xf)?.align.wrap === true;
    return !held && c.input.s.split("\n").some((line) => textPoints(model, c, line) > most) ? [c.at] : [];
  });
}
