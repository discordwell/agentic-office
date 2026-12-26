// A new sheet whose table is too wide for any page at a size that reads, so its later pages show figures with nothing
// that says whose they are: the columns that name its rows repeated at the left of each page, turned where that takes
// fewer pages across and no more paper, and held to one page down where it took one before and reads so.
import type { Finding } from "@agentic-office/service/ao/check";
import { printEstimate, type PrintEstimate } from "@agentic-office/service/core/printing";
import { isFilled } from "@agentic-office/service/core/regions";
import { fitsPages, formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { codeOf } from "./book-columns.ts";
import { cureOf, READS } from "./book-cure.ts";
import { across, both, type Laid } from "./book-laid.ts";
import { listed } from "./book-places.ts";

/** Rows named at the left with figures on a later page, or nobody looks for a name there. */
const LEAST = 3;
/** Rows that would need more than a page if they were this much taller go on to a second one in some program, as each gives a row of wrapped text a height of its own. */
const TALLER = 1.1;

/** How the sheet prints with its names on each page: the pages across, all of them, and whether it is held to one page down. */
interface Laying {
  readonly across: number;
  readonly papers: number;
  readonly tall: boolean;
}

/** Whether a cell says in words or by a day what its row is. */
const names = (model: WorkbookModel, c: CellModel): boolean => {
  const { kind } = c.cached ?? c.input;
  return kind === "text" || (kind === "number" && formatKind(codeOf(model, c)) === "date");
};

/** The rows that go on past column `first`, and how many of them the columns up to `keys` name. */
function rowsPast(model: WorkbookModel, { cells }: SheetModel, first: number, keys: number): { readonly all: number; readonly named: number } {
  const rows = cells.rowNumbers().map((r) => cells.row(r).filter(isFilled));
  const past = rows.filter((row) => row.some((c) => c.at.col > first));
  const named = past.filter((row) => row.some((c) => c.at.col <= keys && names(model, c)));
  return { all: past.length, named: named.length };
}

export function rowNamesFinding(l: Laid): Finding[] {
  const { model, sheet, office } = l;
  if (sheet.print.titleCols !== null || !both(l, (e) => e.bare.wide > 1 && e.across.length > 1)) return [];
  const keys = Math.max(1, sheet.frozen?.cols ?? 0);
  const { all, named } = rowsPast(model, sheet, office.across[0]?.last ?? 1, keys);
  if (named < LEAST || named * 2 < all || cureOf(model, sheet) !== null) return [];
  const repeated = (landscape: boolean, page: SheetModel["print"]["page"] = sheet.print.page, size = 1): PrintEstimate =>
    printEstimate(model, { ...sheet, paper: { ...sheet.paper, scale: (sheet.paper.scale ?? 100) * size }, print: { ...sheet.print, landscape, page, titleCols: { first: 1, last: keys } } });
  const lay = (landscape: boolean): Laying => {
    const [free, held] = [repeated(landscape), repeated(landscape, { ...sheet.print.page, tall: 1 })];
    const turns = landscape !== sheet.print.landscape;
    const tall = !fitsPages(sheet.print) && repeated(landscape, sheet.print.page, turns ? TALLER : 1).down > 1 && printEstimate(model, sheet).down === 1 && held.down === 1 && held.scale >= READS;
    return { across: free.across.length, papers: free.across.length * (tall ? 1 : free.down), tall };
  };
  const [as, turned] = [lay(sheet.print.landscape), lay(true)];
  // Names that take most of a page leave each page a column or two.
  if (Math.min(as.across, turned.across) > office.across.length + 1) return [];
  const turn = turned.across < as.across && turned.papers <= as.papers;
  const { tall } = turn ? turned : as;
  const last = columnLetters(keys);
  const [which, them] = keys === 1 ? ["column A", "that column"] : [`columns A to ${last}`, "those columns"];
  const openpyxl = [`print_title_cols = "A:${last}"`, ...(turn ? ['page_setup.orientation = "landscape"'] : []), ...(tall ? ["sheet_properties.pageSetUpPr.fitToPage = True", "page_setup.fitToWidth = 0", "page_setup.fitToHeight = 1"] : [])].join(", ");
  const steps = [`repeat ${them} at the left of each page`, ...(turn ? ["turn it to landscape"] : []), ...(tall ? ["set it to one page tall"] : [])];
  return [
    {
      key: `printnames ${sheet.name}`,
      at: `sheet "${sheet.name}"`,
      seen: `it prints ${across(l)} pages across, and only the first shows what its rows are, ${which}`,
      fix: `${listed(steps).replace(/^r/u, "R")} (openpyxl: ${openpyxl})`,
      rank: 3,
    },
  ];
}
