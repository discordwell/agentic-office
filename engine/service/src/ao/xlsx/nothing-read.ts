// The cells at the end of a fill a workbook save wrote, on rows past the last with data, that show a value though their
// row holds nothing but formulas and each cell they read there is empty: a key of a row that is not there, "_", or a 0,
// which a pivot, a filter or a count of the column takes for a row. Each is named with the line that ends the fill at the last row with data. A fill
// none of whose rows has data is a sheet to be filled in, and one that shows nothing on such rows is made for them.
import { isFilled, shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, type Area } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { areaNow } from "./new-looks.ts";

const printed = (c: CellModel | undefined, model: WorkbookModel): string =>
  c === undefined ? "" : shownText(c, model).shown.trim();

/** Whether the formula reads cells of its own row and each is empty, on a row where nothing is typed. */
function readsNothing(s: SheetModel, c: CellModel): boolean {
  if (s.cells.row(c.at.row).some((x) => isFilled(x) && x.formula === null)) return false;
  const mine = (c.formula?.refs ?? []).flatMap((ref) =>
    (ref.kind === "cell" || ref.kind === "range") && ref.sheet === null && ref.range.top === c.at.row && ref.range.bottom === c.at.row
      ? [ref.range]
      : [],
  );
  const cells = mine.flatMap((a) => s.cells.row(c.at.row).filter((x) => x.at.col >= a.left && x.at.col <= a.right));
  return mine.length > 0 && !cells.some(isFilled);
}

/** The rows at the end of the column's fill whose formulas read nothing on their row, under one that reads something. */
function idle(s: SheetModel, a: Area): CellModel[] {
  const out: CellModel[] = [];
  for (let row = a.bottom; row >= a.top; row--) {
    const c = s.cells.get(row, a.left);
    if (c?.formula == null || !readsNothing(s, c)) return c?.formula == null ? [] : out;
    out.unshift(c);
  }
  return [];
}

/** A line for each fill the save wrote that shows values on rows past the last with data. */
export function nothingRead(
  after: WorkbookModel,
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  return edits.flatMap((e) => {
    if (e.kind !== "fill") return [];
    const s = after.sheets.find((x) => x.name === named(e.sheet));
    const a = areaNow(e, edits);
    if (s === undefined || a === null || a.left !== a.right || a.top === a.bottom) return [];
    const shown = idle(s, a).flatMap((c) => (printed(c, after) === "" ? [] : [{ row: c.at.row, text: printed(c, after) }]));
    const [first, last] = [shown[0], shown.at(-1)];
    if (first === undefined || last === undefined) return [];
    const at = (top: number, bottom: number): string => formatA1({ ...a, top, bottom }, null);
    const [cells, does] = first === last ? ["cell", "shows"] : ["cells", "show"];
    return [
      `${s.name} ${at(first.row, last.row)}: ${last.row - first.row + 1} ${cells} of ${at(a.top, a.bottom)} on rows that hold nothing for the formula to read ${does} ${JSON.stringify(first.text)}: end its line there at the last row with data, \`${at(a.top, first.row - 1)}: =${s.cells.get(a.top, a.left)?.formula?.stored ?? ""}\` in ${e.from.file}`,
    ];
  });
}
