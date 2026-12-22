// What a program that saved the workbook again left out, or wrote in place of a value. LibreOffice 24.2 drops the style
// of every table, which then stands in Excel without its colours, stripes and lines. Its words for an error, "Err:502",
// stand typed where a script wrote a sheet from what LibreOffice showed.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel, TableModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Tables and formulas named one by one; past this many they are counted. */
const NAMED = 3;
/** Error words of so many kinds in one column are a list of them. */
const LIST = 3;
const ERROR = /^Err:\d{3}$/u;

/** Whether the change gave the rows of a table fills of their own, in place of its style. */
function filled(model: WorkbookModel, sheet: SheetModel, { range }: TableModel): boolean {
  for (let row = range.top + 1; row <= range.bottom; row++)
    if (sheet.cells.row(row).some((c) => c.at.col >= range.left && c.at.col <= range.right && model.styles.classOf(c.xf)?.fill != null)) return true;
  return false;
}

/** The tables that had a style before the change and name none now. */
export function unstyled({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const lost = [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    old.tables.flatMap((had) => {
      const table = sheet.tables.find((t) => t.name === had.name);
      if (had.style === null || table === undefined || table.style !== null) return [];
      return filled(now.model, sheet, table) && !filled(was.model, old, had) ? [] : [{ sheet, table, style: had.style }];
    }),
  );
  const [first] = lost;
  if (first === undefined) return [];
  const one = lost.length === 1;
  const names = lost.slice(0, NAMED).map(({ sheet, table }) => `"${table.name}" on sheet "${sheet.name}"`);
  const more = lost.length > NAMED ? `, ${lost.length - NAMED} more` : "";
  return [{
    key: `unstyled ${lost.map((l) => l.table.name).join(" ")}`,
    at: `table${one ? "" : "s"} ${more === "" ? listed(names) : `${names.join(", ")}${more}`}`,
    seen: `${one ? `has lost its style, ${first.style}` : `have lost their styles, the first ${first.style}`}, so Excel shows ${one ? "it without that style's" : "them without their styles'"} colours, stripes and lines`,
    fix: `Give ${one ? "it that style" : "each its own"} again as the file before the change has it (openpyxl: ws.tables["${first.table.name}"].tableStyleInfo); LibreOffice may drop it as it saves, so do this after its last save`,
    rank: 2,
  }];
}

const errorOf = (c: CellModel): string | null => (c.formula === null && c.input.kind === "text" && ERROR.test(c.input.s) ? c.input.s : null);
const errorsOn = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => errorOf(c) !== null));

/** LibreOffice's words for an error that stand typed in cells, which the file before did not hold. */
export function errorWords({ was, now }: BookLook): Finding[] {
  const before = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet) => {
    const old = before.get(sheet);
    const all = errorsOn(sheet);
    const formula = (c: CellModel): string | null => old?.cells.get(c.at.row, c.at.col)?.formula?.stored ?? null;
    const lists = [...Map.groupBy(all.filter((c) => formula(c) === null), (c) => c.at.col)].filter(([, on]) => new Set(on.map(errorOf)).size >= LIST).map(([col]) => col);
    const cells = all.filter((c) => !lists.includes(c.at.col));
    const [first] = cells;
    if (first === undefined || (old !== undefined && errorsOn(old).length >= all.length)) return [];
    const one = cells.length === 1;
    const words = [...new Set(cells.map(errorOf))].slice(0, NAMED).join(", ");
    const stood = cells.flatMap((c) => {
      const f = formula(c);
      return f === null ? [] : [`\`=${f}\` in ${formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, null)}`];
    });
    const again = stood.length === 0 ? "Write the value there, or the formula that gives it" : `Write the formula${stood.length === 1 ? "" : "s"} again, ${listed(stood.slice(0, NAMED))}${stood.length > NAMED ? " and the others" : ""}, mended where ${stood.length === 1 ? "it gives" : "they give"} an error`;
    return [{ key: `errorwords ${sheet.name}`, at: cellsOn(sheet.name, cells.map((c) => c.at)), seen: `${one ? "shows" : "show"} ${words}, LibreOffice's ${one ? "word" : "words"} for an error, typed as text where a value belongs`, fix: again, rank: 1 }];
  });
}
