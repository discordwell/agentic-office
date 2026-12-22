// What the cells of a column hold together, for the finders that judge a cell by the others of its column.
import { isFilled } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";

export const codeOf = (model: WorkbookModel, c: CellModel): string => model.styles.xf(c.xf)?.code ?? "General";
export const plain = (code: string): boolean => ["general", "text"].includes(formatKind(code));
/** A number, or a formula in a form that comes to one or whose value the file does not hold; a plain total tells no form. */
export const numeric = (model: WorkbookModel, c: CellModel): boolean =>
  c.input.kind === "number" || (c.formula !== null && !plain(codeOf(model, c)) && (c.cached === null || c.cached.kind === "number"));

/** The rows around `row` down to the next blank one on either side. */
export function block(sheet: SheetModel, row: number): readonly [number, number] {
  const filled = (r: number): boolean => sheet.cells.row(r).some(isFilled);
  let [first, last] = [row, row];
  while (first > 1 && filled(first - 1)) first--;
  while (filled(last + 1)) last++;
  return [first, last];
}
