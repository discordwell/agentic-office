// A formula that comes to a list, as UNIQUE's, SORT's and FILTER's, which a program wrote into one cell as a plain one or
// as an array formula of that cell: Excel gives it the first value of the list and nothing beside or under it
// ([MS-OI29500], part 1, 18.17.2 e).
import { cut, type Finding } from "@agentic-office/service/ao/check";
import { unprefixedIn } from "@agentic-office/service/core/formula";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Signs of a formula shown. */
const LONG = 120;

/** Functions nobody asks for one value, but for FILTER, which finds one row too. */
export const LISTS: ReadonlySet<string> = new Set(["FILTER", "GROUPBY", "HSTACK", "PIVOTBY", "SEQUENCE", "SORT", "SORTBY", "TEXTSPLIT", "TOCOL", "TOROW", "TRANSPOSE", "UNIQUE", "VSTACK"]);
/** The function that gives the cell its value; past IFERROR and IFNA, the one they guard. */
export const outerOf = (cell: CellModel | undefined): string => /^(?:(?:IFERROR|_xlfn\.IFNA)\()*(?:_xlfn\.)?(?:_xlws\.)?([A-Z]+)\(/iu.exec(cell?.formula?.stored ?? "")?.[1]?.toUpperCase() ?? "";

/** Whether the file holds a cell's formula for that cell alone; one whose list spreads is marked so. */
const forOne = ({ formula }: CellModel): boolean => {
  const over = formula?.storage === "array" ? formula.spill : null;
  return formula?.storage === "plain" || (over !== null && over.top === over.bottom && over.left === over.right);
};

interface List {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
}

/** The cells of such a formula with nothing under them; a FILTER beside its label, or in every row, looks one value up. */
function listsIn(model: WorkbookModel): List[] {
  return model.sheets.flatMap((sheet) => {
    const at = (row: number, col: number): CellModel | undefined => sheet.cells.row(row).find((c) => c.at.col === col && c.input.kind !== "empty");
    return sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell): List[] => {
        const fn = outerOf(cell);
        if (!LISTS.has(fn) || cell.formula === null || !forOne(cell) || unprefixedIn(cell.formula.stored).length > 0 || at(r + 1, cell.at.col) !== undefined) return [];
        const beside = at(r, cell.at.col - 1);
        return fn === "FILTER" && (outerOf(at(r - 1, cell.at.col)) === fn || (beside !== undefined && !LISTS.has(outerOf(beside)))) ? [] : [{ sheet, cell }];
      }),
    );
  });
}

const keyOf = (x: List): string => `${x.sheet.name}\n${x.cell.formula?.relative ?? ""}`;

/** One finding for the workbook, as one program wrote them all. */
export function firstAlone({ was, now }: BookLook): Finding[] {
  const had = new Set(was === null ? [] : listsIn(was.model).map(keyOf));
  const lists = listsIn(now.model).filter((x) => !had.has(keyOf(x)));
  const [first] = lists;
  if (first === undefined) return [];
  const { row, col } = first.cell.at;
  const at = formatA1({ top: row, bottom: row, left: col, right: col }, null);
  const many = lists.length > 1;
  return [
    {
      key: `first alone ${lists.map(keyOf).join(" ")}`,
      at: [...Map.groupBy(lists, (x) => x.sheet.name)].map(([sheet, on]) => cellsOn(sheet, on.map((x) => x.cell.at))).join("; "),
      seen: `\`=${cut(first.cell.formula?.stored ?? "", LONG)}\` in ${at} comes to a list, and Excel shows the first value of it alone, as the file holds it for that one cell${many ? "; the others too" : ""}`,
      fix: `Enter ${many ? "each" : "it"} as an array formula over all the cells that the list fills (openpyxl: ws["${at}"] = ArrayFormula("${at}:...", "=...")${many ? ", and the others so" : ""})`,
      rank: 1,
    },
  ];
}
