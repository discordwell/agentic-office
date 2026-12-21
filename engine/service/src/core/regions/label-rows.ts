// Region detection, what tells a header row from a form's label rows. A form's rows hold a label beside its value, "To: |
// Harbour office": the label ends in a colon, or it is bold beside a plain text as the label of the row next to it is.
// Such a row heads no column. A row of headings whose cells are bold or filled, as the cells under them are not, is a
// table's header whether or not it heads numbers, as a form's empty table heads none yet.
import type { CellModel } from "../sml/model.ts";
import { rowsAfter, type Scope } from "./detect.ts";
import { textOf } from "./grid.ts";
import { allHeadings, typingKind } from "./grid-rows.ts";

const colon = (c: CellModel | undefined): boolean => textOf(c)?.endsWith(":") === true;

const isBold = (s: Scope, c: CellModel | undefined): boolean =>
  c !== undefined && s.grid.styles.classOf(c.xf)?.font.bold === true;

/** A bold text and one plain text beside it, and nothing else in the row. */
function boldLabel(s: Scope, row: number): boolean {
  const [label, value, more] = s.cells(row);
  const texts = textOf(label) !== null && value !== undefined && typingKind(value, s.grid.styles) === "text";
  return texts && more === undefined && isBold(s, label) && !isBold(s, value);
}

/** Whether the row holds a label beside what it labels, not headings over columns. */
export function labelRow(s: Scope, row: number): boolean {
  const here = s.cells(row);
  const next = s.cells(rowsAfter(s, row, 1)[0] ?? 0);
  if (colon(here[0]) && !here.every(colon)) {
    const headed = new Set(here.slice(1).map((c) => c.at.col));
    const numbers = next.some((c) => headed.has(c.at.col) && typingKind(c, s.grid.styles) === "number");
    return colon(next[0]) || !numbers;
  }
  return boldLabel(s, row) && (boldLabel(s, row - 1) || boldLabel(s, row + 1));
}

/** The row's `cells` are headings, each bold or filled, and those of the row right under it look otherwise. */
export function setApart(s: Scope, row: number, cells: readonly CellModel[]): boolean {
  if (!allHeadings(s.grid, cells, 2)) return false;
  const look = (c: CellModel): string => {
    const style = s.grid.styles.classOf(c.xf);
    return `${style?.font.bold === true ? "bold" : ""} ${style?.fill ?? ""}`.trim();
  };
  const under = new Map(s.cells(row + 1).map((c) => [c.at.col, look(c)] as const));
  const values = cells.slice(1).filter((c) => under.has(c.at.col));
  return (
    cells.every((c) => look(c) !== "") &&
    values.length > 0 &&
    values.every((c) => under.get(c.at.col) !== look(c))
  );
}
