// How the sheets of a workbook print that are new, or that a change made print otherwise: columns pushed onto a page of
// their own, a chart or a picture cut by a page's end, and a table over several pages with its heading on the first
// alone. One line a workbook, with the page set-up that mends them in Excel's words and in openpyxl's; a text that alone
// makes a sheet wide is said apart (book-runs.ts). Left alone:
// - a sheet that printed so before, whose set-up is the person's, but for one that now takes more pages across;
// - with no old file known, a workbook whose properties name who saved it last: a person had it, and prints it or not;
// - a sheet of more than ROWS rows, which even one page wide is over 20 pages: a store to filter on a screen;
// - a chart or a picture that stands whole on a page of its own;
// - columns that no page holds at a size that reads (book-cure.ts): a wide working grid, which no set-up makes a page.
import { sheetsNow, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { fileProperties } from "@agentic-office/service/core/opc";
import { pastFirstPage, printEstimate, repeatedRows, type PrintEstimate } from "@agentic-office/service/core/printing";
import { regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { cureOf, cutIn, type Cure } from "./book-cure.ts";
import { across, both, isPicture, laid, type Laid } from "./book-laid.ts";
import { listed } from "./book-places.ts";
import { runFinding, runsWide } from "./book-runs.ts";
import type { BookLook } from "./parts.ts";

const ROWS = 1000;
/** Sheets named; past this many they are counted. */
const NAMED = 4;

/** What is wrong with a sheet's pages, and what mends it. */
interface Page {
  readonly name: string;
  /** `before`: its pages across where they were several before a change that made them more. */
  readonly parted: { readonly pages: string | null; readonly before: string | null; readonly what: string; readonly cure: Cure } | null;
  /** The heading's row that its later pages do not show. */
  readonly heading: number | null;
}

const parts = (l: Laid): boolean => both(l, (e) => e.across.length > 1) || both(l, (e) => cutIn(e).length > 0);

/** What of a sheet its pages part: columns past the first page, named where all programs break it before the same one, and what they cut. */
function whatOf({ model, sheet, mac, office, windows }: Laid): string {
  const wide = mac.across.length > 1 && office.across.length > 1;
  const past = pastFirstPage(model, sheet, 1);
  const cut = cutIn(mac).filter((n) => cutIn(office).includes(n));
  const [chart, picture] = [cut.filter((n) => !isPicture(n)), cut.filter(isPicture)];
  const said: string[] = [];
  if (wide && past.cells) {
    const [first, last] = [office.across[1]?.first ?? 1, Math.max(office.across[1]?.first ?? 1, office.bare.last)];
    const alike = [mac, windows].every((e) => e.across[1] === undefined || e.across[1].first === first);
    const pages = mac.across.length === 2 ? "a page" : "pages";
    const own = !alike ? `its last columns on ${pages} of their own` : first === last ? `column ${columnLetters(last)} on a page of its own` : `columns ${columnLetters(first)} to ${columnLetters(last)} on ${pages} of their own`;
    said.push(`${own}${windows.across.length === 1 ? " (Excel for Windows just fits it)" : ""}`);
  }
  if (chart.length > 0) said.push(chart.length === 1 ? "its chart cut by a page's end" : `${chart.length} charts cut by a page's end`);
  if (picture.length > 0) said.push(picture.length === 1 ? "a picture cut by a page's end" : `${picture.length} pictures cut by a page's end`);
  const at = office.spill?.at;
  if (said.length === 0 && at !== undefined) said.push(`the text of ${formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null)} cut in two`);
  return listed(said);
}

/** The row of the heading that the later pages of a table do not show, in every program that prints them; null where they do. */
function lostHeading(model: WorkbookModel, sheet: SheetModel): number | null {
  const rows = sheet.print.titleRows === null ? repeatedRows(model, sheet) : null;
  const table = rows === null ? undefined : regionsOf(sheet, model).find((r) => r.headerRow === rows.first);
  if (rows === null || table === undefined) return null;
  const e = printEstimate(model, sheet);
  const crossed = [e.rowsDown, ...e.laidDown, e.wholeDown].every((down) => down.some((p, k) => k > 0 && p.first > rows.first && p.first <= table.range.bottom));
  return crossed ? rows.first : null;
}

/** Whether the values of a sheet take more pages across than they did, in every program. */
const widened = (l: Laid, was: Laid): boolean => both(l, (e) => e.bare.wide > Math.max(was.mac.bare.wide, was.office.bare.wide));

function pageOf(l: Laid, was: Laid | null): Page | null {
  const { model, sheet } = l;
  const wider = was !== null && widened(l, was);
  const byText = both(l, (e) => e.bare.wide === 1 && cutIn(e).length === 0);
  const cure = !parts(l) || byText || (was !== null && parts(was) && !wider) || sheet.print.titleCols !== null ? null : cureOf(model, sheet);
  const what = cure === null ? "" : whatOf(l);
  const lost = cure === null && was !== null && lostHeading(was.model, was.sheet) !== null;
  const heading = lost ? null : lostHeading(model, cure?.sheet ?? sheet);
  const parted = cure === null || what === "" ? null : { pages: both(l, (e) => e.across.length > 1) ? across(l) : null, before: wider && was !== null && parts(was) ? across(was) : null, what, cure };
  return parted === null && heading === null ? null : { name: sheet.name, parted, heading };
}

const named = (pages: readonly Page[]): string => {
  const names = pages.slice(0, NAMED).map((p) => `"${p.name}"`);
  return pages.length > NAMED ? `${names.join(", ")} and ${pages.length - NAMED} more` : listed(names);
};

/** What mends the pages, in Excel's words, then in openpyxl's; a sheet is named where not all want the same. */
function setUp(pages: readonly Page[]): string {
  const [parted, heads] = [pages.filter((p) => p.parted !== null), pages.filter((p) => p.heading !== null)];
  const only = (some: readonly Page[], word: string): string => (some.length === pages.length ? "" : ` ${word} ${named(some)}`);
  const cures = [...Map.groupBy(parted, (p) => `${p.parted?.cure.whole === true ? "on one page" : "one page wide and as many pages down as it takes"}${p.parted?.cure.turned === true ? ", in landscape" : ""}`)];
  const who = (on: readonly Page[]): string => (on.length < pages.length ? named(on) : pages.length === 1 ? "it" : "each");
  const set = cures.map(([how, on], k) => `${k === 0 ? "set " : ""}${who(on)} to print ${how}`);
  const rows = [...Map.groupBy(heads, (p) => p.heading)].map(([row, on]) => `row ${row}${only(on, "of")}`);
  const repeat = rows.length === 0 ? [] : [`repeat ${listed(rows)} at the top of each page`];
  const [turned, tall] = [parted.filter((p) => p.parted?.cure.turned === true), parted.filter((p) => p.parted?.cure.whole === false)];
  const words = [
    ...(parted.length === 0 ? [] : [`sheet_properties.pageSetUpPr.fitToPage = True${only(parted, "for")}`]),
    ...(tall.length === 0 ? [] : [`page_setup.fitToHeight = 0${only(tall, "for")}`]),
    ...(turned.length === 0 ? [] : [`page_setup.orientation = "landscape"${only(turned, "for")}`]),
    ...(heads.length === 0 ? [] : [`print_title_rows = "${heads[0]?.heading}:${heads[0]?.heading}"${only(heads, "for")}`]),
  ];
  const first = parted.flatMap((p) => p.parted?.cure.first(pages.length === 1 ? null : `"${p.name}"`) ?? []);
  const said = [...first, ...set, ...repeat].join(", and ");
  return `${said.charAt(0).toUpperCase()}${said.slice(1)} (openpyxl: ${words.join(", ")})`;
}

function pageFinding(pages: readonly Page[]): Finding[] {
  const [first] = pages;
  if (first === undefined) return [];
  const [parted, heads] = [pages.filter((p) => p.parted !== null), pages.filter((p) => p.heading !== null)];
  const one = pages.length === 1;
  const each = parted.slice(0, NAMED).map((p) => `"${p.name}" with ${p.parted?.what ?? ""}${p.parted?.before == null ? "" : `, ${p.parted.pages} pages across and not ${p.parted.before}`}`).join("; ");
  const alone = `it prints ${first.parted?.pages == null ? "" : `${first.parted.pages} pages across${first.parted.before === null ? "" : ` and not ${first.parted.before}`}, `}with ${first.parted?.what ?? ""}`;
  const over = parted.length === 0 ? [] : [one ? alone : `the pages split what belongs together, ${each}`];
  const lost = one ? `only the first of its pages down shows its heading, row ${first.heading}` : `only the first page down of ${heads.length === pages.length ? "each" : named(heads)} shows its heading`;
  const seen = [...over, ...(heads.length === 0 ? [] : [lost])].join("; ");
  return [{ key: `printpage ${pages.map((p) => p.name).join(" ")}`, at: `${one ? "sheet" : "sheets"} ${named(pages)}`, seen, fix: setUp(pages), rank: parted.length === 0 ? 3 : 2 }];
}

/** Whether someone is named as the last to save the workbook. */
const someones = (r: BookRead): boolean => (fileProperties(r.doc).lastModifiedBy ?? "").trim() !== "";

export function printed({ was, now }: BookLook): Finding[] {
  if (was === null && someones(now)) return [];
  const old = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  const each = now.model.sheets.flatMap((sheet) => {
    if (sheet.kind !== "worksheet" || sheet.state !== "visible" || sheet.cells.rowNumbers().length > ROWS || sheet.used === null) return [];
    const before = old.get(sheet);
    return [{ l: laid(now, sheet), before: was === null || before === undefined || before.used === null ? null : laid(was, before) }];
  });
  const pages = each.map(({ l, before }) => pageOf(l, before));
  const runs = each.filter(({ l, before }, k) => pages[k]?.parted == null && runsWide(l) && (before === null ? both(l, (e) => e.bare.wide === 1) : both(l, (e) => e.across.length > before.mac.across.length)));
  return [...pageFinding(pages.flatMap((p) => p ?? [])), ...runs.flatMap(({ l }) => runFinding(l))];
}
