// A new sheet whose table is too wide for any page at a size that reads, so its later pages show figures with nothing
// that says whose they are: the columns that name its rows repeated at the left of each page, turned where that takes
// fewer pages.
import type { Finding } from "@agentic-office/service/ao/check";
import { printEstimate } from "@agentic-office/service/core/printing";
import { isFilled } from "@agentic-office/service/core/regions";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { cureOf } from "./book-cure.ts";
import { across, both, type Laid } from "./book-laid.ts";

/** Rows named at the left with figures on a later page, or nobody looks for a name there. */
const LEAST = 3;

/** The rows that go on past column `first`, and how many of them the columns up to `keys` name in words. */
function rowsPast({ cells }: SheetModel, first: number, keys: number): { readonly all: number; readonly named: number } {
  const rows = cells.rowNumbers().map((r) => cells.row(r).filter(isFilled));
  const past = rows.filter((row) => row.some((c) => c.at.col > first));
  const named = past.filter((row) => row.some((c) => c.at.col <= keys && (c.cached ?? c.input).kind === "text"));
  return { all: past.length, named: named.length };
}

export function rowNamesFinding(l: Laid): Finding[] {
  const { model, sheet, office } = l;
  if (sheet.print.titleCols !== null || !both(l, (e) => e.bare.wide > 1 && e.across.length > 1)) return [];
  const keys = Math.max(1, sheet.frozen?.cols ?? 0);
  const { all, named } = rowsPast(sheet, office.across[0]?.last ?? 1, keys);
  if (named < LEAST || named * 2 < all || cureOf(model, sheet) !== null) return [];
  const repeated = (landscape: boolean): number =>
    printEstimate(model, { ...sheet, print: { ...sheet.print, landscape, titleCols: { first: 1, last: keys } } }).across.length;
  const [as, turned] = [repeated(sheet.print.landscape), repeated(true)];
  // Names that take most of a page leave each page a column or two.
  if (Math.min(as, turned) > office.across.length + 1) return [];
  const turn = turned < as;
  const last = columnLetters(keys);
  const [which, them] = keys === 1 ? ["column A", "that column"] : [`columns A to ${last}`, "those columns"];
  const openpyxl = `print_title_cols = "A:${last}"${turn ? ', page_setup.orientation = "landscape"' : ""}`;
  return [
    {
      key: `printnames ${sheet.name}`,
      at: `sheet "${sheet.name}"`,
      seen: `it prints ${across(l)} pages across, and only the first shows what its rows are, ${which}`,
      fix: `Repeat ${them} at the left of each page${turn ? " and turn it to landscape" : ""} (openpyxl: ${openpyxl})`,
      rank: 3,
    },
  ];
}
