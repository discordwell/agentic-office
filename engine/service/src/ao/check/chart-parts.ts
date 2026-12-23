// A chart as a part of its document, for what two versions of it draw differently: its kind, its title and its series in a
// line each, and a row a category with a column a series. A workbook's chart draws cells that are told of by themselves, so
// that of it the kind, the title and which cells each series draws are told, and those are the same where they moved with
// their rows.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, parseA1, type PartName } from "@agentic-office/types";
import { attr, mainDocumentPart, namedPart, partXml } from "../../core/index.ts";
import { readChart, type ChartPoints, type ChartRead } from "../../core/charts/index.ts";
import type { ChartModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { shownText } from "../../core/regions/index.ts";
import { renderNumber } from "../../core/sml/numfmt.ts";
import { colsNow, rowsNow } from "./book-rows.ts";
import { sheetsNow, type BookRead } from "./book-things.ts";
import { every, type DeckRead } from "./deck-things.ts";
import type { Cell, Line, LinePairs, Lines, Part } from "./lines.ts";
import { partAt } from "./media.ts";
import { slidesNow } from "./slide-pairs.ts";
import { cut, listed } from "./things.ts";
import type { WordRead } from "./word-read.ts";

/** One series: its line, its column, and what it draws. */
interface Series {
  readonly line: Line;
  readonly name: string;
  readonly values: readonly string[];
  /** Of a workbook: the cells it draws, its categories' and its name's. */
  readonly cells: readonly string[];
}
/** A chart, where it stands, and what it is known by there. */
interface Chart {
  /** The slide, the sheet, or the text. */
  readonly home: unknown;
  readonly title: string;
  readonly frame: string;
  readonly kind: Line;
  readonly titled: Line | null;
  readonly series: readonly Series[];
  readonly rows: readonly { readonly label: string; readonly line: Line }[];
  /** The workbook whose cells it draws. */
  readonly book: WorkbookModel | null;
}

const tidy = (t: string): string => t.normalize("NFC").replace(/\s+/gu, " ").trim();
const line = (text: string, cells: Line["cells"] = null, heads: Line["heads"] = new Map()): Line => ({ text, said: text, cells, heads, row: null, noted: false, looks: [] });
const cell = (shown: string, at: string): Cell => ({ key: shown, shown, formula: null, at, looks: [] });

/** A figure without the last digits, which each program stores as it rounds. */
const figure = (n: number): string => String(Number(n.toPrecision(Number.isInteger(n) ? 15 : 9)) + 0);
/** A category as the chart shows it: a date or a year stored as a figure too. */
function labelAt({ points, formatCode }: ChartPoints, k: number, date1904: boolean): string {
  const v = points[k] ?? null;
  if (v === null || typeof v === "string") return tidy(v ?? "");
  const drawn = formatCode === null || formatCode === "General" ? null : renderNumber({ kind: "number", n: v }, formatCode, date1904);
  return drawn !== null && "shown" in drawn ? tidy(drawn.shown) : figure(v);
}

/** Categories a chart is read to. */
const ROWS = 5000;

function rowsOf({ series, date1904 }: ChartRead, names: readonly string[]): Chart["rows"] {
  const labels = series.map((s) => Array.from({ length: Math.min(ROWS, Math.max(s.categories.count, s.values.count)) }, (_, k) => labelAt(s.categories, k, date1904)));
  const stated = labels.filter((l) => l.some((t) => t !== ""));
  const all = stated[0] ?? [];
  // Points that each series has a place of its own for, as a scatter's.
  const isShared = stated.every((l) => l.every((t, k) => t === all[k]));
  const heads = new Map(names.map((n, s) => [s + 1, n] as const));
  return Array.from({ length: Math.max(0, ...labels.map((l) => l.length)) }, (_, k) => {
    const label = (isShared ? (all[k] ?? "") : "") || `point ${k + 1}`;
    const at = /\p{L}/u.test(label) ? "" : `at ${label}`;
    const values = series.flatMap(({ values: { points } }, s) => {
      const v = points[k] ?? null;
      if (v === null) return [];
      const shown = typeof v === "number" ? figure(v) : tidy(v);
      return [[s + 1, cell(isShared ? shown : `${labels[s]?.[k] ?? ""}, ${shown}`, at)] as const];
    });
    return { label, line: line([label, ...values.map(([, c]) => c.shown)].join(" | "), new Map([[0, cell(label, `category ${k + 1}`)], ...values]), heads) };
  });
}

/** Its title; null for the name of its only series, which a program draws over it by itself and another writes out. */
const titleLine = (title: string, names: readonly string[]): Line | null => (title === "" || (names.length === 1 && names[0] === title) ? null : line(`title: ${title}`));
const kindOf = (words: readonly string[]): string => `${listed([...new Set(words)])} chart`;

/** A chart of a deck or a Word file, by the values stored in it. */
function drawnChart(home: unknown, frame: string, read: ChartRead): Chart {
  const names = read.series.map((s, k) => tidy(s.name?.text ?? "") || `series ${k + 1}`);
  const title = tidy(read.title?.text ?? "");
  return {
    ...{ home, title, frame, kind: line(kindOf(read.plots.map((p) => p.words))), titled: titleLine(title, names) },
    series: read.series.map((s, k) => ({ line: line(`series: ${names[k] ?? ""}`), name: names[k] ?? "", values: s.values.points.map((v) => (typeof v === "number" ? figure(v) : (v ?? ""))), cells: [] })),
    rows: rowsOf(read, names),
    book: null,
  };
}

/** Each chart as a part, by its title, else the name of its frame where others stand beside it. */
function partsOf(charts: readonly Chart[], where: (c: Chart) => string): Part[] {
  return charts.map((of): Part => {
    const beside = charts.filter((c) => c.home === of.home);
    const name = of.title !== "" ? ` "${cut(of.title, 60)}"` : beside.length === 1 ? "" : of.frame !== "" ? ` "${cut(of.frame, 60)}"` : ` ${beside.indexOf(of) + 1}`;
    return { of, name: `the chart${name}${where(of)}`, lines: [...(of.titled === null ? [] : [of.titled]), of.kind, ...of.series.map((s) => s.line), ...of.rows.map((r) => r.line)], placed: [], chart: true };
  });
}

/** Each of `a` with the one of `b` that it is: by what `keys` say in turn, where one of either alone says it, then by `alike`. */
function partners<T>(a: readonly T[], b: readonly T[], keys: readonly ((x: T) => string)[], alike: (x: T, y: T, i: number, k: number) => boolean): Map<T, T> {
  const out = new Map<T, T>();
  const taken = new Set<T>();
  const pair = (x: T, y: T): void => void (out.set(x, y), taken.add(y));
  for (const key of keys) {
    const [olds, news] = [a.filter((x) => !out.has(x)), b.filter((y) => !taken.has(y))].map((xs) => Map.groupBy(xs, key));
    for (const [k, xs] of olds ?? []) {
      const [[x, ...others], [y, ...more]] = [xs, news?.get(k) ?? []];
      if (k !== "" && x !== undefined && y !== undefined && others.length + more.length === 0) pair(x, y);
    }
  }
  for (const [i, x] of a.entries()) {
    if (out.has(x)) continue;
    const y = b.find((n, k) => !taken.has(n) && alike(x, n, i, k));
    if (y !== undefined) pair(x, y);
  }
  return out;
}

/** The chart of the new file that each of the old one's is, `home`: where the place it stands in is now. */
function chartsNow(was: readonly Chart[], now: readonly Chart[], home: (h: unknown) => unknown): Map<unknown, unknown> {
  const out = new Map<unknown, unknown>();
  for (const [h, olds] of Map.groupBy(was, (c) => c.home)) {
    const news = now.filter((c) => c.home === home(h));
    const both = partners(olds, news, [(c) => `${c.title}|${c.frame}`, (c) => c.title, (c) => c.frame], (_x, _y, i, k) => olds.length === news.length && i === k);
    for (const [o, n] of both) out.set(o, n);
  }
  return out;
}

const HALF = 0.5;
const sharesValues = (a: Series, b: Series): boolean => a.values.filter((v, k) => v !== "" && v === b.values[k]).length > a.values.length * HALF;

function seriesNow(a: Chart, b: Chart): Map<Series, Series> {
  const isAs = a.series.length === b.series.length;
  return partners(a.series, b.series, [(s) => s.name, (s) => s.cells[0] ?? ""], (x, y, i, k) => (isAs && i === k) || sharesValues(x, y));
}

/** Where cells a series drew, "Data!B2:B5", stand in the workbook as it is now. */
function movedTo(ref: string, was: WorkbookModel, now: WorkbookModel): string {
  const at = parseA1(ref);
  const old = was.sheets.find((s) => at.ok && s.name === at.sheet);
  const is = old === undefined ? undefined : sheetsNow(was, now).get(old);
  if (!at.ok || at.whole !== null || old === undefined || is === undefined) return ref;
  const rows = rowsNow(old, is);
  const cols = colsNow(old, is, rows);
  const { top, bottom, left, right } = at.range;
  const [t, b, l, r] = [rows.now.get(top) ?? top, rows.now.get(bottom) ?? bottom, cols.now.get(left) ?? left, cols.now.get(right) ?? right];
  return formatA1({ top: t, bottom: b, left: l, right: r }, is.name);
}

/** The lines and columns of a chart as they were, each with the one it is now. */
function chartPairs(was: Part, now: Part): LinePairs {
  const [a, b] = [was.of as Chart, now.of as Chart];
  const series = seriesNow(a, b);
  const rows = partners(a.rows, b.rows, [(r) => r.label], (_x, _y, i, k) => a.rows.length === b.rows.length && i === k);
  const cols = new Map([...series].map(([o, n]) => [a.series.indexOf(o) + 1, b.series.indexOf(n) + 1] as const));
  const to: [Line, Line][] = [[a.kind, b.kind], ...(a.titled === null || b.titled === null ? [] : [[a.titled, b.titled] as [Line, Line]])];
  const { book } = a;
  const drawn = new Map([...series].map(([o, n]) => [o.line, [o, n]] as const));
  /** A series that draws the cells it drew, wherever they stand now. */
  const isSame = (o: Line): boolean => {
    const [x, y] = drawn.get(o) ?? [];
    return book !== null && b.book !== null && x !== undefined && y !== undefined && x.cells.every((ref, k) => ref === y.cells[k] || movedTo(ref, book, b.book ?? book) === y.cells[k]);
  };
  return {
    to: new Map([...to, ...[...series].map(([o, n]) => [o.line, n.line] as const), ...[...rows].map(([o, n]) => [o.line, n.line] as const)]),
    column: (n) => (n === 0 ? 0 : cols.get(n)),
    isSame,
  };
}

/** How a kind of file's charts are read. */
type Charts<R> = Pick<Lines<R>, "parts" | "same">;

/** What a file is asked of its charts more than once; its model never changes. */
const read = new WeakMap<object, readonly Chart[]>();
function once(of: object, charts: () => Chart[]): readonly Chart[] {
  const had = read.get(of) ?? charts();
  read.set(of, had);
  return had;
}

/** The chart a part of the file draws; null for none, and for one of the later kinds, whose values are not read. */
function chartAt(doc: OpenDocument, part: PartName, home: unknown, frame: string): Chart[] {
  const x = partXml(doc, part);
  const chart = x?.ok === true ? readChart(x.xml.tokens) : null;
  return chart === null || chart.ex || chart.plots.length === 0 ? [] : [drawnChart(home, frame, chart)];
}

const inDeck = (r: DeckRead): readonly Chart[] =>
  once(r, () => r.deck.slides.flatMap((s) => every(s.pieces).flatMap((p) => (p.kind !== "chart" ? [] : (p.kept?.parts ?? []).flatMap((part) => chartAt(r.doc, part, s, p.name))))));
const deckCharts: Charts<DeckRead> = {
  parts: (r: DeckRead): Part[] => partsOf(inDeck(r), ({ home }) => ` on slide ${r.deck.slides.findIndex((s) => s === home) + 1}`),
  same: (was: DeckRead, now: DeckRead): Map<unknown, unknown> => {
    const { to } = slidesNow(was, now);
    return chartsNow(inDeck(was), inDeck(now), (h) => new Map<unknown, unknown>(to).get(h));
  },
};

const TEXT = "the text";
const inWord = (r: WordRead): readonly Chart[] =>
  once(r, () => {
    const main = mainDocumentPart(r.doc);
    const n = namedPart(r.doc, main);
    const parts = (n?.name ?? []).flatMap((name, el) => (n !== null && /\}:chart$/u.test(name ?? "") ? (partAt(r.doc, main, attr(n, el, "r", "id") ?? null) ?? []) : []));
    return parts.flatMap((part) => chartAt(r.doc, part, TEXT, ""));
  });
const wordCharts: Charts<WordRead> = {
  parts: (r: WordRead): Part[] => partsOf(inWord(r), () => ""),
  same: (was: WordRead, now: WordRead): Map<unknown, unknown> => chartsNow(inWord(was), inWord(now), (h) => h),
};

/** Cells as `formatA1` writes them; a name typed in the chart as it is. */
function cellsSaid(ref: string | null): string {
  const at = parseA1(ref ?? "");
  return at.ok && at.whole === null && at.sheet !== null ? formatA1(at.range, at.sheet) : (ref ?? "").replace(/^"(.*)"$/su, "$1");
}
/** What the cell that names a series holds, or the name typed in the chart. */
function nameOf(book: WorkbookModel, ref: string | null): string {
  const at = parseA1(ref ?? "");
  const cell = at.ok ? book.sheets.find((s) => s.name === at.sheet)?.cells.get(at.range.top, at.range.left) : undefined;
  return cell === undefined ? cellsSaid(ref) : tidy(shownText(cell, book).shown);
}
function bookChart(book: WorkbookModel, home: SheetModel, c: ChartModel): Chart {
  const title = tidy(c.title ?? "");
  const names = c.series.map((s) => nameOf(book, s.name));
  const kinds = [...(c.stack === null ? [] : [c.stack === "percent" ? "100% stacked" : c.stack]), c.kind ?? listed([...new Set(c.plots.map((p) => p.replace(/Chart$/u, "")))])];
  return {
    ...{ home, title, frame: "", kind: line(kindOf([kinds.join(" ")])), titled: titleLine(title, names) },
    series: c.series.map((s, k) => {
      const [name = "", drawn, along] = [names[k], cellsSaid(s.values), cellsSaid(s.categories)];
      return { line: line(`series: ${[name, drawn, ...(along === "" ? [] : [`by ${along}`])].filter((t) => t !== "").join(", ")}`), name, values: [], cells: [drawn, along] };
    }),
    rows: [],
    book,
  };
}
const inBook = ({ model }: BookRead): readonly Chart[] => once(model, () => model.sheets.flatMap((s) => s.charts.map((c) => bookChart(model, s, c))));
const bookCharts: Charts<BookRead> = {
  parts: ({ model, doc }: BookRead): Part[] => partsOf(inBook({ model, doc }), ({ home }) => ` on sheet "${(home as SheetModel).name}"`),
  same: (was: BookRead, now: BookRead): Map<unknown, unknown> => {
    const to = new Map<unknown, unknown>(sheetsNow(was.model, now.model));
    return chartsNow(inBook(was), inBook(now), (h) => to.get(h));
  },
};

/** Such a file with its charts as parts beside the others. */
const withCharts = <R>(kind: Lines<R>, charts: Charts<R>): Lines<R> => ({
  ...kind,
  parts: (r) => [...kind.parts(r), ...charts.parts(r)],
  same: (was, now) => new Map([...kind.same(was, now), ...charts.same(was, now)]),
  pairs: (was, now) => (was.chart === true && now.chart === true ? chartPairs(was, now) : kind.pairs(was, now)),
});
export const withDeckCharts = (kind: Lines<DeckRead>): Lines<DeckRead> => withCharts(kind, deckCharts);
export const withWordCharts = (kind: Lines<WordRead>): Lines<WordRead> => withCharts(kind, wordCharts);
export const withBookCharts = (kind: Lines<BookRead>): Lines<BookRead> => withCharts(kind, bookCharts);
