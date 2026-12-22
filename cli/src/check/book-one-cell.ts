// Formulas that want an array formula and are not entered as one, as a script writes =SUM(IF(A2:A9="x",B2:B9)): Excel
// takes one cell of the range, or shows #VALUE!, where other programs, and ao's own reckoning, may give the whole sum.
import { cut, type Finding } from "@agentic-office/service/ao/check";
import { listAsOne, type ListAsOne } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Signs of a formula shown. */
const LONG = 120;

interface One {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly text: string;
  readonly is: ListAsOne;
}

const a1 = ({ row, col }: { readonly row: number; readonly col: number }): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);

/** The cells of such a formula; none where the same one stands in several rows beside the range, each of which may mean its own cell of it. */
function onesIn(model: WorkbookModel): One[] {
  return model.sheets.flatMap((sheet) => {
    const all = sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell): One[] => {
        const is = listAsOne(cell);
        return is === null ? [] : [{ sheet, cell, text: cell.formula?.stored ?? "", is }];
      }),
    );
    const beside = Map.groupBy(all.filter((x) => x.is.takes !== null), (x) => x.text);
    return all.filter((x) => x.is.takes === null || beside.get(x.text)?.length === 1);
  });
}

const keyOf = (x: One): string => `${x.sheet.name}\n${x.cell.formula?.relative ?? ""}`;

/** What Excel makes of the first of them, and the others with it. */
function seenOf(first: One, more: boolean): string {
  const { range, takes, fails } = first.is;
  const does = takes === null ? (fails ? "comes to #VALUE! in Excel" : `reckons with #VALUE! in place of ${range} in Excel`) : `reckons with ${a1(takes)} alone of ${range} in Excel`;
  return `\`=${cut(first.text, LONG)}\` in ${a1(first.cell.at)} ${does}, which takes ${fails ? range : "the range"} whole there only in an array formula, and this is a plain one${more ? "; so are the others" : ""}`;
}

/** One finding for those that fail and one for those that take a cell of the range. */
export function oneCells({ was, now }: BookLook): Finding[] {
  const had = new Set(was === null ? [] : onesIn(was.model).map(keyOf));
  const mine = onesIn(now.model).filter((x) => !had.has(keyOf(x)));
  return [...Map.groupBy(mine, (x) => x.is.takes === null).values()].flatMap((on): Finding[] => {
    const [first] = on;
    if (first === undefined) return [];
    const at = a1(first.cell.at);
    const { whole } = first.is;
    const many = on.length > 1;
    return [{
      key: `one cell ${on.map(keyOf).join(" ")}`,
      at: [...Map.groupBy(on, (x) => x.sheet.name)].map(([sheet, of]) => cellsOn(sheet, of.map((x) => x.cell.at))).join("; "),
      seen: seenOf(first, many),
      fix: whole !== null && whole.length <= LONG && on.every((x) => x.is.whole !== null) ? `Write SUMPRODUCT in place of SUM, ${many ? "the first " : ""}as \`=${whole}\`` : `Enter ${many ? "each" : "it"} as an array formula (openpyxl: ws["${at}"] = ArrayFormula("${at}", "=...")${many ? ", and the others so" : ""})`,
      rank: 1,
    }];
  });
}

/** Whether what a cell shows is said of its formula by this finder: an error or a value of ao's own reckoning is no second fault. */
export const takesOneCell = (cell: CellModel | undefined): boolean => cell !== undefined && listAsOne(cell) !== null;
