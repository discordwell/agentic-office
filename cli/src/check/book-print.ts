// How the sheets of a workbook print that are new, or that a change made print otherwise: columns pushed onto a page of
// their own, a chart or a picture cut by a page's end, a column of notes wider than its paper, whose lines lose their
// ends (book-past-edge.ts), a chart beside a table that shrinks one set to a page's width to less than half its size, and
// a table over several pages with its heading on the first alone. One line a workbook, with the page set-up that mends them in Excel's words and in openpyxl's; a text that alone
// makes a sheet wide is said apart (book-runs.ts), and so is one that only leaves its frame (book-over-frame.ts). Left alone:
// - a sheet that printed so before, whose set-up is the person's, but for one that now takes more pages across;
// - a new sheet that prints as an old one with the same headings did: this month's list as last month's;
// - with no old file known, a workbook whose properties name who saved it last: a person had it, and prints it or not;
// - a sheet of more than ROWS rows, which even one page wide is over 20 pages: a store to filter on a screen;
// - a chart or a picture that stands whole on a page of its own;
// - columns that no page holds at a size that reads (book-cure.ts), but for the names of their rows (book-row-names.ts).
import { sheetsNow, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { fileProperties } from "@agentic-office/service/core/opc";
import { pastFirstPage, printEstimate, repeatedRows } from "@agentic-office/service/core/printing";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import { fitsPages, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { cureOf, cutIn, READS, type Cure } from "./book-cure.ts";
import { across, both, facesKnown, isPicture, laid, type Laid } from "./book-laid.ts";
import { overFrames } from "./book-over-frame.ts";
import { listed } from "./book-places.ts";
import { narrower, pastEdge } from "./book-past-edge.ts";
import { rowNamesFinding } from "./book-row-names.ts";
import { runFinding, runsSmall, runsWide, SMALL } from "./book-runs.ts";
import type { BookLook } from "./parts.ts";

const ROWS = 1000;
/** Headings that a sheet shares with an older one from which on it is the next of its kind. */
const HEADINGS = 4;
/** Rows under a table that read as its footnotes; more are a part of their own. */
const FOOTNOTES = 3;
/** Pages of a table's rows from which on its heading is missed more than it is in the way under its last one. */
const MANY = 5;
/** Sheets named; past this many they are counted. */
const NAMED = 4;

/** What is wrong with a sheet's pages, and what mends it. */
interface Page {
  readonly name: string;
  readonly parted: Parted | null;
  /** The heading's row that its later pages do not show. */
  readonly heading: number | null;
}
/** What a sheet's pages part. */
interface Parted {
  /** "3 pages across", with those before a change that made them more; null where it prints one page across. */
  readonly pages: string | null;
  /** The columns past the first page, "column G on a page of its own"; null where there are none. */
  readonly columns: string | null;
  /** Of a sheet that printed as many pages across before: which of them stood past the first page then, "column G alone"; null for any other. */
  readonly before: string | null;
  /** Whether one program has the columns on the first page, and only the ends of texts that run on past it. */
  readonly orTexts: boolean;
  /** Excel for Windows prints them on the first page. */
  readonly fits: boolean;
  /** What a page's end cuts, "chart", "2 pictures". */
  readonly cut: readonly string[];
  /** The column with pages of its own, "A", that is wider than its paper; null for none. */
  readonly edge: string | null;
  /** Of a sheet that is set to one page across and that its charts or pictures shrink: the percent it prints at, and what does it, "chart". */
  readonly small: { readonly at: number; readonly by: string } | null;
  readonly cure: Cure;
}

/** Whether a text that runs on, and no column of values, makes the sheet print over one page across, in one program at least. */
const textAlone = (l: Laid): boolean => both(l, (e) => e.bare.wide === 1) || (runsWide(l) && [l.mac, l.office].some((e) => e.bare.wide === 1));
/** The percent under which nobody reads a print, and how many times larger the sheet would print without what stands beside its cells: with the texts that run on past them, and by the charts and pictures alone. */
const [HALF, LARGER, FRAMES] = [50, 1.4, 1.15];
/** Whether the charts or pictures beside its cells shrink a sheet that prints one page across. */
function shrunk(l: Laid): boolean {
  if (l.sheet.charts.length === 0 || !both(l, (e) => e.across.length === 1 && e.scale < HALF)) return false;
  const cells = printEstimate(l.model, { ...l.sheet, charts: [] });
  return cells.bare.scale >= l.mac.scale * LARGER && cells.scale >= l.mac.scale * FRAMES;
}
const parts = (l: Laid): boolean => both(l, (e) => e.across.length > 1) || both(l, (e) => cutIn(e).length > 0);

/** The columns past the first page, named where all programs break it before the same one; null where only texts or charts pass it. */
function columnsPast({ model, sheet, mac, office, windows }: Laid, isPushed: boolean): string | null {
  if (mac.across.length === 1 || office.across.length === 1 || !pastFirstPage(model, sheet, 1).cells) return null;
  const [first, last] = [office.across[1]?.first ?? 1, Math.max(office.across[1]?.first ?? 1, office.bare.last)];
  const pages = mac.across.length === 2 ? "a page" : "pages";
  if (office.bare.wide === 1) return office.spill === null ? null : `its last columns or the ends of its texts on ${pages} of their own`;
  const starts = [mac, office, windows].flatMap((e) => e.across[1]?.first ?? []);
  if (!facesKnown(model) || starts.some((n) => n !== first)) return !isPushed && starts.includes(last) ? "at least its last column on a page of its own" : `its last columns on ${pages} of their own`;
  return first === last ? `column ${columnLetters(last)} on a page of its own` : `columns ${columnLetters(first)} to ${columnLetters(last)} on ${pages} of their own`;
}

/** Charts and pictures by their numbers: "chart", "2 pictures". */
function framesSaid(all: readonly number[]): string[] {
  const count = (ns: readonly number[], word: string): string[] => (ns.length === 0 ? [] : [ns.length === 1 ? word : `${ns.length} ${word}s`]);
  return [...count(all.filter((n) => !isPicture(n)), "chart"), ...count(all.filter(isPicture), "picture")];
}
/** What a page's end cuts, in both programs. */
const cutsOf = ({ mac, office }: Laid): string[] => framesSaid(cutIn(mac).filter((n) => cutIn(office).includes(n)));

/** "3 pages across and not 2"; "several" where programs differ. */
function pagesOf(l: Laid, was: Laid | null): string {
  const [now, before] = [across(l), was === null ? "" : across(was)];
  return `${now} pages across${was === null ? "" : before === "several" || now === "several" ? ", more than before" : ` and not ${before}`}`;
}

/** Whether a row reads as a heading: two cells or more, all of them words, all bold. */
const isHeading = (model: WorkbookModel, sheet: SheetModel, row: number): boolean => {
  const cells = sheet.cells.row(row).filter(isFilled);
  return cells.length > 1 && cells.every((c) => c.formula === null && c.input.kind === "text" && model.styles.classOf(c.xf)?.font.bold === true);
};

/**
 * The row of the heading that the later pages of a table do not show, in every program that prints them; null where they
 * do, and where a repeated one would stand over another table, over notes, or over a page that holds no row of its table.
 */
function lostHeading(model: WorkbookModel, sheet: SheetModel): number | null {
  const rows = sheet.print.titleRows === null ? repeatedRows(model, sheet) : null;
  const regions = regionsOf(sheet, model);
  const table = rows === null ? undefined : regions.find((r) => r.headerRow === rows.first);
  if (rows === null || table === undefined) return null;
  const { bottom } = table.range;
  const under = sheet.cells.rowNumbers().filter((r) => r > bottom && sheet.cells.row(r).some(isFilled));
  const e = printEstimate(model, sheet);
  const layings = [e.rowsDown, ...e.laidDown, e.wholeDown, ...e.brokenDown];
  // Tables one under another in the same columns can be read as one: a heading further down tells, there or beside it.
  if (sheet.cells.rowNumbers().some((r) => r > rows.last && r <= bottom && isHeading(model, sheet, r))) return null;
  const next = layings.map((down) => down[1]?.first ?? Infinity);
  // Over many pages of its rows, one that ends in a few rows of another part may show the heading above those too.
  if (!layings.every((down) => down.filter((p) => p.first <= bottom).length >= MANY)) {
    if (under.length > FOOTNOTES || regions.some((r) => r.headerRow !== null && r.headerRow > rows.last && next.some((first) => r.range.bottom >= first))) return null;
    if (layings.some((down) => down.some((p) => p.first > bottom && under.some((r) => r >= p.first && r <= p.last)))) return null;
  }
  return layings.every((down) => down.some((p, k) => k > 0 && p.first > rows.first && p.first <= bottom)) ? rows.first : null;
}

/** Whether a sheet prints more pages across in every program than it did there. */
const moreAcross = (l: Laid, was: Laid): boolean => (["mac", "office"] as const).every((p) => l[p].across.length > was[p].across.length);
/** Whether it does for its values. */
const widened = (l: Laid, was: Laid): boolean => moreAcross(l, was) && (["mac", "office"] as const).every((p) => l[p].bare.wide > was[p].bare.wide);

/** Whether columns that stood on the first page across are on a later one now, in every program, as wider ones before them push them there. */
const pushed = (l: Laid, was: Laid): boolean =>
  l.sheet.used?.right === was.sheet.used?.right && (["mac", "office"] as const).every((p) => was[p].across.length > 1 && l[p].across.length >= was[p].across.length && (l[p].across[1]?.first ?? 1) < (was[p].across[1]?.first ?? 1));
/** Which columns stood past the first page across. */
function stoodPast({ office }: Laid): string {
  const [first, last] = [office.across[1]?.first ?? 1, Math.max(office.across[1]?.first ?? 1, office.bare.last)];
  return first === last ? `column ${columnLetters(last)} alone was` : `columns ${columnLetters(first)} to ${columnLetters(last)} were`;
}

function pageOf(l: Laid, was: Laid | null): Page | null {
  const { model, sheet } = l;
  const wider = was !== null && widened(l, was);
  const byText = textAlone(l) && both(l, (e) => cutIn(e).length === 0);
  const isPushed = was !== null && !wider && parts(was) && pushed(l, was);
  const isNew = was === null || !parts(was) || wider || isPushed;
  const past = was !== null && pastEdge(was) !== null ? null : pastEdge(l);
  // A set-up that takes in all columns is said first; a sheet of that column alone has none.
  const whole = !parts(l) || byText || !isNew || (past !== null && l.mac.across.length === 1) ? null : cureOf(model, sheet);
  const edge = whole === null ? past : null;
  const cure = sheet.print.titleCols !== null ? null : edge === null ? whole : narrower(l, edge);
  const held = edge === null && !parts(l) && shrunk(l) && (was === null || !shrunk(was)) ? cureOf(model, sheet) : null;
  if (held !== null) {
    const by = framesSaid(sheet.charts.map((c) => c.n)).join(" and ");
    // Its own set-up does where the chart alone is moved.
    const cure: Cure = !held.turned && printEstimate(model, { ...sheet, charts: held.sheet.charts }).scale >= READS ? { ...held, asIs: true } : held;
    return { name: sheet.name, parted: { pages: null, columns: null, before: null, orTexts: false, fits: false, cut: [], edge: null, small: { at: l.mac.scale, by }, cure }, heading: null };
  }
  const [columns, cut] = [edge === null ? columnsPast(l, isPushed) : null, cutsOf(l)];
  const wide = both(l, (e) => e.across.length > 1);
  const parted = cure === null || (columns === null && cut.length === 0 && edge === null) ? null : { pages: wide ? pagesOf(l, wider && was !== null && parts(was) ? was : null) : null, columns, before: isPushed && was !== null && columns !== null ? stoodPast(was) : null, orTexts: l.office.bare.wide === 1, fits: l.windows.across.length === 1, cut, edge, small: null, cure };
  const lost = was !== null && lostHeading(was.model, was.sheet) !== null;
  const heading = lost ? null : lostHeading(model, parted?.cure.sheet ?? sheet);
  return parted === null && heading === null ? null : { name: sheet.name, parted, heading };
}

const named = (pages: readonly Page[]): string => {
  const names = pages.slice(0, NAMED).map((p) => `"${p.name}"`);
  return pages.length > NAMED ? `${names.join(", ")} and ${pages.length - NAMED} more` : listed(names);
};

/** What mends the pages, a mend for each set-up in Excel's words, then openpyxl's words for all of them once. */
function setUp(pages: readonly Page[]): string {
  const one = pages.length === 1;
  const how = ({ parted, heading }: Page): string =>
    parted === null
      ? `to repeat row ${heading} on each page`
      : `to one page${parted.cure.whole ? "" : " wide"}${parted.cure.turned ? ", landscape" : ""}${heading === null ? "" : `, row ${heading} repeated on each page`}`;
  const sets = [...Map.groupBy(pages.filter((p) => p.parted?.cure.asIs !== true), how)];
  const set = sets.map(([to, on]) => `${one ? "it" : on.length === pages.length ? "each" : named(on)} ${to}`);
  const first = pages.flatMap((p) => p.parted?.cure.first(one ? null : `"${p.name}"`) ?? []);
  const cures = pages.flatMap((p) => (p.parted === null || p.parted.cure.asIs === true ? [] : [p.parted.cure]));
  const rows = [...new Set(pages.flatMap((p) => p.heading ?? []))];
  const some = (which: readonly unknown[], word: string): string => (which.length === cures.length ? "" : `for ${word} `);
  const [turned, tall, whole] = [cures.filter((c) => c.turned), cures.filter((c) => !c.whole), cures.filter((c) => c.whole)];
  // openpyxl fits a sheet to one page by itself, but for one that is fitted to other numbers of pages.
  const fitted = (on: readonly Cure[], is: (p: SheetModel["print"]) => boolean): boolean => on.some(({ from }) => fitsPages(from) && !is(from));
  const words = [
    ...(cures.length === 0 ? [] : ["sheet_properties.pageSetUpPr.fitToPage = True"]),
    ...(fitted(cures, (p) => p.fitWidth) ? ["page_setup.fitToWidth = 1"] : []),
    ...(fitted(whole, (p) => p.page.tall === 1) ? [`${some(whole, "one page")}page_setup.fitToHeight = 1`] : []),
    ...(tall.length === 0 ? [] : [`${some(tall, "one page wide")}page_setup.fitToHeight = 0`]),
    ...(turned.length === 0 ? [] : [`${some(turned, "landscape")}page_setup.orientation = "landscape"`]),
    ...(rows.length === 0 ? [] : [`print_title_rows = ${rows.map((r) => `"${r}:${r}"`).join(" or ")}`]),
  ];
  const upper = (x: string): string => `${x.charAt(0).toUpperCase()}${x.slice(1)}`;
  // The set-up alone would shrink the print past reading: what comes first is said to be needed for it.
  const ordered = first.length > 0 && set.length > 0 && !pages.some((p) => p.parted?.cure.asIs === true);
  const said = ordered ? `First ${first.join("; ")}, or the print gets too small to read. Then set ${set.join("; ")}` : [...first, ...(set.length === 0 ? [] : [`set ${set.join("; ")}`])].map(upper).join(". ");
  return words.length === 0 ? said : `${said} (openpyxl: ${words.join(", ")})`;
}

/** What the pages of one sheet part: "it prints 2 pages across, with column G on a page of its own and its chart cut by a page's end". */
function oneSeen({ pages, columns, before, fits, cut, edge, small }: Parted): string {
  if (small !== null) return `set to one page across, it prints at about ${small.at}% of its size, as its ${small.by} ${/^\d| and /u.test(small.by) ? "stand" : "stands"} beside its cells`;
  if (edge !== null) return `its column ${edge} is wider than its paper, whose edge cuts the ends off its lines in print`;
  const what = [...(columns === null ? [] : [`${columns}${before === null ? "" : `, where ${before}`}${fits ? " (Excel for Windows just fits it)" : ""}`]), ...cut.map((c) => `${/^\d/u.test(c) ? "" : "its "}${c} cut by a page's end`)];
  return `it prints ${pages === null ? "" : `${pages}, `}with ${listed(what)}`;
}

/** The same of several sheets, each cause once. */
function allSeen(pages: readonly Page[]): string[] {
  const wide = pages.filter((p) => p.parted !== null && p.parted.columns !== null);
  const fits = wide.filter((p) => p.parted?.fits === true);
  const edges = pages.flatMap((p) => (p.parted?.edge == null ? [] : [`column ${p.parted.edge} of "${p.name}"`]));
  const small = pages.flatMap((p) => (p.parted?.small == null ? [] : [`"${p.name}" at about ${p.parted.small.at}%`]));
  const cut = pages.flatMap((p) => (p.parted?.cut ?? []).map((c) => `${/^\d/u.test(c) ? "" : "the "}${c} of "${p.name}"`));
  return [
    ...(wide.length === 0 ? [] : [`${wide.length === pages.length ? "each prints" : `${named(wide)} ${wide.length === 1 ? "prints" : "print"}`} several pages across, with columns${wide.some((p) => p.parted?.orTexts === true) ? " or the ends of texts" : ""} on pages of their own${fits.length === 0 ? "" : ` (Excel for Windows just fits ${named(fits)})`}`]),
    ...(cut.length === 0 ? [] : [`a page's end cuts ${listed(cut)}`]),
    ...(small.length === 0 ? [] : [`set to one page across, ${listed(small)} of ${small.length === 1 ? "its" : "their"} size, as what stands beside ${small.length === 1 ? "its" : "their"} cells takes room (charts, pictures)`]),
    ...(edges.length === 0 ? [] : [`${listed(edges)} ${edges.length === 1 ? "is wider than its" : "are wider than their"} paper, whose edge cuts the ends off the lines in print`]),
  ];
}

function pageFinding(pages: readonly Page[]): Finding[] {
  const [first] = pages;
  if (first === undefined) return [];
  const heads = pages.filter((p) => p.heading !== null);
  const one = pages.length === 1;
  const parted = one ? (first.parted === null ? [] : [oneSeen(first.parted)]) : allSeen(pages);
  const lost = one ? `only the first of its pages down shows its heading, row ${first.heading}` : `only the first page down of ${heads.length === pages.length ? "each" : named(heads)} shows its heading`;
  const seen = [...parted, ...(heads.length === 0 ? [] : [lost])].join("; ");
  return [{ key: `printpage ${pages.map((p) => p.name).join(" ")}`, at: `${one ? "sheet" : "sheets"} ${named(pages)}`, seen, fix: setUp(pages), rank: parted.length === 0 ? 3 : 2 }];
}

/** Whether someone is named as the last to save the workbook. */
const someones = (r: BookRead): boolean => (fileProperties(r.doc).lastModifiedBy ?? "").trim() !== "";

/** The texts of each table's headings with their columns, but of tables with too few to be told apart. */
const headingsOf = (model: WorkbookModel, sheet: SheetModel): string[][] =>
  regionsOf(sheet, model).flatMap(({ headerRow }) => {
    const texts = headerRow === null ? [] : sheet.cells.row(headerRow).flatMap((c) => (c.input.kind === "text" && c.formula === null ? [`${c.at.col} ${c.input.s.trim()}`] : []));
    return texts.length < HEADINGS ? [] : [texts];
  });

/** An old sheet that people see, with a table whose headings this new one has in the same columns, as which it prints; null where there is none. */
function likeIt(was: BookRead, l: Laid): Laid | null {
  const own = headingsOf(l.model, l.sheet).map((texts) => new Set(texts));
  if (own.length === 0) return null;
  for (const s of was.model.sheets) {
    if (s.kind !== "worksheet" || s.state !== "visible" || s.used === null || s.cells.rowNumbers().length > ROWS || !headingsOf(was.model, s).some((h) => own.some((o) => h.every((x) => o.has(x))))) continue;
    const as = laid(was, s);
    if (pageOf(l, as) === null) return as;
  }
  return null;
}

export function printed(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null && someones(now)) return [];
  const old = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  const each = now.model.sheets.flatMap((sheet) => {
    if (sheet.kind !== "worksheet" || sheet.state !== "visible" || sheet.cells.rowNumbers().length > ROWS || sheet.used === null) return [];
    const [l, before] = [laid(now, sheet), old.get(sheet)];
    if (was === null || before?.used === null) return [{ l, before: null }];
    return [{ l, before: before === undefined ? likeIt(was, l) : laid(was, before) }];
  });
  const pages = each.map(({ l, before }) => pageOf(l, before));
  const small = ({ l, before }: (typeof each)[number]): boolean => runsSmall(l) && (before === null || both(before, (e) => e.scale >= SMALL));
  const more = ({ l, before }: (typeof each)[number]): boolean => runsWide(l) && (before === null ? textAlone(l) : moreAcross(l, before));
  const runs = each.filter((x, k) => pages[k]?.parted == null && (small(x) || more(x)));
  const beyond = each.filter((e, k) => e.before === null && pages[k]?.parted == null && !runs.includes(e));
  const wide = new Set(runs.map(({ l }) => l.sheet.name));
  return [...pageFinding(pages.flatMap((p) => p ?? [])), ...runs.flatMap(({ l }) => runFinding(l)), ...beyond.flatMap(({ l }) => rowNamesFinding(l)), ...overFrames(look, wide)];
}
