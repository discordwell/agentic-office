// A workbook's book.md and names.md. book.md is the sheets in tab order, a line each with its number, its name and
// how it shows and prints: `2. Staff · frozen at A5 · prints row 4 atop each page · prints column A at the left of
// each page · A4 · one page wide · landscape`, with every setting of its pages the file holds (core/printing
// page-words.ts), and `opens here` on the line of the sheet the file opens on. A save renames, moves, adds, hides and
// removes sheets, sets panes and printing, and the sheet it opens on, from it. names.md is the defined names with what
// each refers to and shows, read only: no operation writes a name.
import { columnLetters, formatA1, type Area, type PageSettings } from "@agentic-office/types";
import { pageSaid } from "../../core/printing/index.ts";
import type { DefinedName, SheetModel, TableModel, WorkbookModel } from "../../core/sml/index.ts";
import { cellKey } from "./sheet.ts";
import { cellText } from "./text.ts";

export interface SheetLine {
  /** Its place in tab order at the layout, from 1: the line's key. */
  readonly n: number;
  readonly name: string;
  readonly hidden: boolean;
  /** The top-left cell of the scrolling pane, "A5"; null when nothing is frozen. */
  readonly frozen: string | null;
  readonly titleRows: { readonly first: number; readonly last: number } | null;
  readonly titleCols: { readonly first: number; readonly last: number } | null;
  readonly fitWidth: boolean;
  readonly landscape: boolean;
  readonly page: PageSettings;
  /** The file opens on it. */
  readonly opens: boolean;
}

/** The word of the line of the sheet the file opens on. */
export const OPENS = "opens here";

/** The used range a delete of the sheet names, "A1:H40", or "" for an empty sheet. */
export const usedOf = (sheet: SheetModel): string =>
  sheet.used === null ? "" : formatA1(sheet.used, null);

const sheetLineOf = (sheet: SheetModel, n: number, opens: boolean): SheetLine => ({
  n,
  name: sheet.name,
  hidden: sheet.state !== "visible",
  frozen:
    sheet.frozen === null || (sheet.frozen.rows === 0 && sheet.frozen.cols === 0)
      ? null
      : cellKey(sheet.frozen.rows + 1, sheet.frozen.cols + 1),
  titleRows: sheet.print.titleRows,
  titleCols: sheet.print.titleCols,
  fitWidth: sheet.print.fitWidth,
  landscape: sheet.print.landscape,
  page: sheet.print.page,
  opens,
});

/** A workbook's sheets as book.md gives them. */
export const sheetLinesOf = (model: WorkbookModel): SheetLine[] =>
  model.sheets.map((s, k) => sheetLineOf(s, k + 1, s.key === model.opens));

/** Rows a sheet repeats atop its pages, in the words of its line. */
export const repeatWords = (first: number, last: number): string =>
  `prints ${first === last ? `row ${first}` : `rows ${first} to ${last}`} atop each page`;

/** The words after a sheet's name: how it shows and prints. */
export function wordsOf(s: Omit<SheetLine, "n" | "name">): string[] {
  const t = s.titleRows;
  const c = s.titleCols;
  const said = new Map(pageSaid(s.page));
  const at = (...keys: readonly (keyof PageSettings)[]): string[] =>
    keys.flatMap((k) => {
      const words = said.get(k);
      said.delete(k);
      return words === undefined ? [] : [words];
    });
  const [a, z] = c === null ? ["", ""] : [columnLetters(c.first), columnLetters(c.last)];
  return [
    ...(s.hidden ? ["hidden"] : []),
    ...(s.frozen === null ? [] : [`frozen at ${s.frozen}`]),
    ...(t === null ? [] : [repeatWords(t.first, t.last)]),
    ...(c === null
      ? []
      : [`prints ${a === z ? `column ${a}` : `columns ${a} to ${z}`} at the left of each page`]),
    ...at("area", "paper"),
    ...(s.fitWidth ? ["one page wide"] : []),
    ...at("wide", "tall", "scale"),
    ...(s.landscape ? ["landscape"] : []),
    ...said.values(),
    ...(s.opens ? [OPENS] : []),
  ];
}

export const bookLine = (s: SheetLine): string => [`${s.n}. ${s.name}`, ...wordsOf(s)].join(" · ");

/** The file: a book of one sheet opens on it, which its line leaves out. */
export function bookText(name: string, sheets: readonly SheetLine[]): string {
  return [
    `# The sheets of ${name} in tab order, one a line: each sheet's cells are in sheets/<its name>.md.`,
    ...sheets.map((s) => bookLine(sheets.length > 1 ? s : { ...s, opens: false })),
    "",
  ].join("\n");
}

const a1 = (r: Area): string => formatA1(r, null);

/** What a name shows when it names one cell. */
function shows(model: WorkbookModel, sheet: SheetModel | undefined, r: Area): string {
  if (sheet === undefined || r.top !== r.bottom || r.left !== r.right) return "";
  const c = sheet.cells.get(r.top, r.left);
  const t = c === undefined ? "" : cellText(c, model);
  const value = t.startsWith("=") ? t.slice(t.indexOf(" → ") + 3) : t;
  return value === "" ? "" : ` → ${value}`;
}

/** A defined name's line: its sheet where it is of one alone, what it refers to and, for one cell, what that shows. */
export function nameLine(model: WorkbookModel, n: DefinedName): string {
  const ref = n.refs.length === 1 ? n.refs[0] : undefined;
  // One without its "$" is another cell for each that uses the name.
  const cells = ref !== undefined && (ref.kind === "cell" || ref.kind === "range") && !ref.absolute.includes(false) ? ref : null;
  const sheet = model.sheets.find((s) => s.key === cells?.sheet);
  const value = cells === null ? "" : shows(model, sheet, cells.range);
  const scope = n.scope === null ? "" : ` (on ${model.sheets.find((s) => s.key === n.scope)?.name ?? "one sheet"})`;
  return `${n.name}${scope}${n.hidden ? " (hidden)" : ""}: ${n.formula}${value}`;
}
export const tableLine = (s: SheetModel, t: TableModel): string =>
  `table ${t.name}: ${s.name}!${a1(t.range)}${t.query === null ? "" : `, filled by a query whose name is ${t.query}`}`;

export function namesText(model: WorkbookModel): string {
  // Each sheet's own file says what of it prints.
  const lines = model.names.filter((n) => n.builtin === null).map((n) => nameLine(model, n));
  const tables = model.sheets.flatMap((s) => s.tables.map((t) => tableLine(s, t)));
  return [
    "# The workbook's defined names and tables, read only: a save writes no name. A formula can use each by its name.",
    ...(lines.length === 0 ? ["(no names)"] : lines),
    ...tables,
    "",
  ].join("\n");
}
