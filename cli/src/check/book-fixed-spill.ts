// A formula that filled as many cells as its list is long, FILTER's or SORT's in today's Excel, and that a save made an
// array formula of the cells it filled then: openpyxl and LibreOffice leave out the cell's mark and the part that says
// what the mark means ([MS-XLSX] 2.6.80). It shows the same until the list grows.
import { cut, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { LISTS, outerOf } from "./book-first-alone.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Signs of a formula shown. */
const LONG = 80;

const cellsOf = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]);
/** What makes a list longer or shorter with what it reads: how many rows fit or differ, or a range with no last row. */
const GROWS = /\b(?:FILTER|UNIQUE|GROUPBY|PIVOTBY|TEXTSPLIT|TOCOL|TOROW|ANCHORARRAY)\(|\[|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![A-Z\d(])/u;
const mayGrow = (c: CellModel): boolean => c.formula?.storage === "dynamic_array" && LISTS.has(outerOf(c)) && GROWS.test(c.formula.stored);

export function fixedSpill({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const fixed = [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    const spilt = new Set(cellsOf(old).filter(mayGrow).map((c) => c.formula?.relative ?? ""));
    return spilt.size === 0 ? [] : cellsOf(sheet).flatMap((c) => (c.formula?.storage === "array" && c.formula.spill !== null && spilt.has(c.formula.relative) ? [{ sheet, c, over: c.formula.spill }] : []));
  });
  const [first] = fixed;
  if (first === undefined) return [];
  const one = fixed.length === 1;
  return [
    {
      ...{ key: `fixed spill ${fixed.map((f) => `${f.sheet.name} ${f.c.formula?.relative ?? ""}`).join("|")}`, rank: 1 },
      at: [...Map.groupBy(fixed, (f) => f.sheet.name)].map(([name, on]) => cellsOn(name, on.map((f) => f.c.at))).join("; "),
      seen: `${one ? "" : "these formulas, the first "}\`=${cut(first.c.formula?.stored ?? "", LONG)}\`${one ? "" : ","} filled as many cells as ${one ? "its list is" : "their lists are"} long, and ${one ? "fills" : "each fills"} the cells of today's list alone now${one ? "" : ", the first"}, ${formatA1(first.over, null)}: a longer list will be cut off there and a shorter one show #N/A, as the save left out what marks such a formula`,
      fix: `Write cm="1" on ${one ? "its <c>" : "the <c> of each"} in the sheet's XML, and put xl/metadata.xml back from the file as it was, with its lines in [Content_Types].xml and xl/_rels/workbook.xml.rels (openpyxl keeps none of them), or have ${one ? "it" : "them"} entered anew in Excel`,
    },
  ];
}
