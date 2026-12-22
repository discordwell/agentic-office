// How a sheet prints after a save set it up, in a receipt's words: pages across and down, the scale, and what sets the
// width when the print is small; the pages at its end that print nothing, what takes them out unless the save's own
// look lines formatted their rows, the print area that leaves them out, and whether ao look draws them; for a new
// sheet's set-up that no line asked for, what was set and why, with the paper a new book's sheets take and what tells it.
import { printPagesText, type PrintPages, type SheetApplied } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import { drawsRows, filledPages, pageSaid, paperTold, printPagesOf, type Filled } from "../../core/printing/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { repeatWords } from "./book.ts";
import { bookLine, printsSmall, withoutCause } from "./small-print.ts";

export type Print = Extract<SheetApplied["layout"][number], { fact: "print" }>;

/** The cells the save's look lines gave their looks, each on its sheet as the saved workbook names it. */
export type Looked = readonly { readonly sheet: string; readonly area: Area }[];

interface Rows {
  readonly first: number;
  readonly last: number;
}

/** The rows of `band` that a look line of the save formatted on `sheet`, first to last; null for none. */
function formatted(looks: Looked, sheet: string, band: Rows): Rows | null {
  const on = looks.filter(
    (l) => l.sheet === sheet && l.area.top <= band.last && l.area.bottom >= band.first,
  );
  if (on.length === 0) return null;
  return {
    first: Math.max(band.first, Math.min(...on.map((l) => l.area.top))),
    last: Math.min(band.last, Math.max(...on.map((l) => l.area.bottom))),
  };
}

/** The words that keep the empty pages a sheet ends with from print, on its line in book.md, and when to widen them. */
function filledSaid(sheet: SheetModel, f: Filled): string {
  const page = { ...sheet.print.page, area: formatA1(f.area, null) };
  const words = bookLine(sheet, { ...sheet, print: { ...sheet.print, page } }).join("");
  return `${words} keeps those pages from print, to be widened once rows past ${f.area.bottom} are filled`;
}

/**
 * The print area that keeps the empty pages a sheet ends with from print, `when` the rows on them are for filling in;
 * [] for a sheet whose last page shows something.
 */
export function filledLines(model: WorkbookModel, sheet: SheetModel, when: string): string[] {
  const f = filledPages(model, sheet);
  return f === null ? [] : [`${when}, ${filledSaid(sheet, f)}`];
}

/**
 * "; pages 2 to 22 down show no value, as rows 3 to 1000 hold none yet: ...", with that print area; the area alone
 * after `printed` that says which print nothing; "" for none.
 */
export function pagesEmpty(model: WorkbookModel, sheet: SheetModel, printed: PrintPages): string {
  const f = filledPages(model, sheet);
  if (f === null) return "";
  if (printed.blank !== undefined) return `; if they are filled on screen, ${filledSaid(sheet, f)}`;
  const { first, last } = f.pages;
  const which = first === last ? `page ${first} down shows` : `pages ${first} to ${last} down show`;
  return `; ${which} no value, as rows ${f.rows.first} to ${f.rows.last} hold none yet: if they are filled on screen, ${filledSaid(sheet, f)}`;
}

/**
 * After the pages that print nothing: the deletion that takes them out, but not of rows the save formatted, which are
 * kept for the rows to come; the print area that leaves them out; and that ao look draws none of them when no cell of
 * their rows holds anything.
 */
function blankLine(band: Rows, after: WorkbookModel, sheet: SheetModel | undefined, name: string, looks: Looked): string {
  const kept = formatted(looks, name, band);
  const cut =
    kept === null
      ? `; if nothing in them is needed, \`delete rows ${String(band.first)} to ${String(band.last)}\` in the sheet's file takes those pages out, and a table there ends at its used rows`
      : `; this save formatted rows ${String(kept.first)} to ${String(kept.last)} for the rows to come, so they stay`;
  const when = kept === null ? "; if rows are still to come" : "; if they are filled on screen";
  const area = sheet === undefined ? "" : filledLines(after, sheet, when).join("");
  const drawn =
    sheet === undefined || drawsRows(sheet, band.first, band.last)
      ? ""
      : "; ao look draws none of those pages, as LibreOffice leaves out a page with no value or formula on it";
  return `${cut}${area}${drawn}`;
}

/** The rows a sheet repeats atop its pages, in the words of its line in book.md; none for none. */
function repeated(sheet: SheetModel | undefined): string[] {
  const rows = sheet?.print.titleRows ?? null;
  return rows === null ? [] : [repeatWords(rows.first, rows.last)];
}

/**
 * How a sheet prints after the save set it up: pages across and down, the scale, and what sets the width when the
 * print is small, but where that is said in a flag of its own (small-print.ts); for a new sheet's
 * set-up that no line asked for, what was set and why. `looks`: the cells the save's look lines formatted.
 */
export function printLine(f: Print, after: WorkbookModel, looks: Looked): string {
  const sheet = after.sheets.find((s) => s.name === f.sheet);
  const pages = sheet === undefined ? f.pages : printPagesOf(after, sheet);
  // Pages that print nothing are not the set-up's doing: what takes them out is said with them, as ao look says it.
  const empty = sheet === undefined ? "" : pagesEmpty(after, sheet, pages);
  const blank =
    pages.blankRows === undefined ? empty : blankLine(pages.blankRows, after, sheet, f.sheet, looks);
  const small = sheet !== undefined && printsSmall(after, sheet) === "flag";
  const off = f.off === undefined ? "" : `; no longer set: ${f.off.map((w) => `\`${w}\``).join(", ")}`;
  const how = `${f.sheet} ${printPagesText(small ? withoutCause(pages) : pages)}${blank}${off}`;
  if (f.set !== "default") {
    const header = f.rowsChosen === true ? repeated(sheet) : [];
    return `${how}${header.map((w) => `. This save also set \`${w}\`, its header: take those words off its line in book.md to print it once`).join("")}`;
  }
  const paper = sheet === undefined ? undefined : pageSaid(sheet.print.page).get("paper");
  const set = [
    ...(paper === undefined ? [] : [paper]),
    f.fitWidth ? "one page wide" : "as wide as its columns",
    ...(f.landscape ? ["landscape"] : []),
    ...repeated(sheet),
  ];
  return `${how}. This save set it up as for every new sheet, ${set.join(" · ")}: change that set-up on the sheet's line in book.md`;
}

/**
 * The paper the sheets of a new book print on, once for them all, and what tells it; that none is named where nothing
 * does. null where someone named one, or a sheet that printed before gives them theirs.
 */
export function paperLine(set: readonly Print[], after: WorkbookModel): string | null {
  const names = new Set(set.map((f) => f.sheet));
  const made = after.sheets.find((s) => names.has(s.name));
  if (made === undefined || set.some((f) => f.paperChosen !== true)) return null;
  if (after.sheets.some((s) => s.cells.count > 0 && !names.has(s.name))) return null;
  const paper = pageSaid(made.print.page).get("paper");
  if (paper === undefined)
    return "Nothing tells the country of its text, so no paper is named: Excel prints on each printer's own, reckoned here as Letter. ` · A4` on a sheet's line in book.md sets A4";
  const told = paperTold(after);
  if (told === null || told.size !== made.print.page.paper) return null;
  const other = paper === "A4" ? "Letter" : "A4";
  return `The paper is ${paper}, as ${told.why}: \` · ${other}\` in its place on a sheet's line in book.md sets ${other}`;
}
