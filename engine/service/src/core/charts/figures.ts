// A chart's figures given again, in a deck as in a Word document: its series set, added or taken out and its categories
// given again, written to its embedded workbook through the workbook core and to the chart part's references and caches,
// so Office and LibreOffice draw the same points as the workbook holds. A chart whose data is a workbook outside the
// file that the application reloads is refused; one with no workbook, or a linked one it does not reload, is written in
// its caches, which is all a viewer reads.
import type { ChartKeptWhy, OpenDocument } from "@agentic-office/contracts";
import { parseA1, type PartName } from "@agentic-office/types";
import type { WorkbookModel } from "../sml/index.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { BlockMove } from "./book-tables.ts";
import type { BookCell } from "./book-write.ts";
import { cellLabels, labelCellsMoved } from "./cell-labels.ts";
import { paletteOf } from "./colours.ts";
import { placesOf, withoutEmpty } from "./combine.ts";
import { chartSource, openEmbedded, refCells, type ChartSource } from "./data.ts";
import { blockCells, blockOf, headed, linesAfter, madeRoom, pointsAfter, refsAfter, type Block, type Refs } from "./layout.ts";
import type { ChartRead } from "./model.ts";
import type { PointsFrom } from "./points.ts";
import type { SeriesColours } from "./series-look.ts";
import type { Ground } from "./shades.ts";
import { categoryAxis, tickLabelsAt, tickLabelSplice } from "./tick-labels.ts";
import { dataSplices, type DataOut } from "./write.ts";

/** What a chart draws after a change: its categories, and each series' name and points in the order it draws them. */
export interface Figures {
  /** null: those the chart has, which are not given. */
  readonly categories: readonly number[] | readonly string[] | null;
  readonly series: readonly FigureRow[];
}
export interface FigureRow {
  /** null: the series keeps what it says of its name, or says none, as it did. */
  readonly name: string | null;
  readonly values: readonly (number | null)[];
  /** A scatter's x values, where each series has its own and this one is given others. */
  readonly x?: readonly (number | null)[];
  /** It is given no values: its points, and its cells, stay as they are, and `values` counts them. */
  readonly stays?: true;
  /** The chart's series it is, from 0; null for a new one. */
  readonly from: number | null;
  /** The code its own values are drawn in; absent: the one it has. */
  readonly format?: string | undefined;
  /** Which of its old points each of its points is (points.ts), where they stand otherwise: what the chart draws at one alone goes with it. */
  readonly points?: PointsFrom | undefined;
}

/** Why a chart's figures are not written. */
export interface NotWritten {
  readonly why: ChartKeptWhy;
  readonly detail: string;
}
const kept = (why: ChartKeptWhy, detail: string): NotWritten => ({ why, detail });

/** The plots whose data is written: one series of points per category, or per x value. */
const DATA_PLOTS = new Set([
  "barChart",
  "bar3DChart",
  "lineChart",
  "line3DChart",
  "pieChart",
  "pie3DChart",
  "doughnutChart",
  "areaChart",
  "area3DChart",
  "radarChart",
  "surfaceChart",
  "surface3DChart",
  "ofPieChart",
  "stockChart",
  "scatterChart",
]);
/** Those that draw their first series alone. */
const PIES = new Set(["pieChart", "pie3DChart", "ofPieChart"]);

/** Why no figures are written into a chart of this kind; null for one that takes them. */
export function kindKept(t: XmlTokens, read: ChartRead): NotWritten | null {
  if (read.ex || read.plots.length === 0) return kept("kind", "it is a chart type this version does not read");
  if (read.plots.length > 1 && placesOf(t, read) === null) return kept("plots", `it combines ${read.plots.length} chart types`);
  const [plot] = read.plots;
  return plot === undefined || !DATA_PLOTS.has(plot.local) ? kept("kind", `it is a ${plot?.words ?? "chart"} chart`) : null;
}

/** Where a chart's figures live; "apart": in the part alone, though a workbook goes with it that no reference of it reads. */
export function figuresSource(doc: OpenDocument, part: PartName, read: ChartRead): ChartSource | { readonly kind: "apart" } {
  const src = chartSource(doc, part, read);
  const cells = (ref: string | null): boolean => {
    const p = ref === null ? null : parseA1(ref);
    return p?.ok === true && p.sheet !== null;
  };
  return src.kind === "embedded" && read.series.length > 0 && read.series.every((s) => !cells(s.values.ref)) ? { kind: "apart" } : src;
}

export interface FiguresIn {
  readonly doc: OpenDocument;
  readonly part: PartName;
  readonly tokens: XmlTokens;
  /** The read whose formats the caches written again carry. */
  readonly read: ChartRead;
  readonly figures: Figures;
  readonly colours: SeriesColours;
  /** The format its value labels take; undefined: the one they have. */
  readonly labelFormat?: string | undefined;
  /** What the series' colours are seen on. */
  readonly ground: Ground | null;
  readonly program: "PowerPoint" | "Word";
  /**
   * A chart none of whose references names a cell of its workbook is written in its part, and the workbook left; and a
   * formula among its figures gives way to them (writtenBook). Absent: both are refused.
   */
  readonly over?: true;
  /** The names of the categories go to the low end where a value first goes below zero, as a bar runs over them there. */
  readonly clear?: true;
}
export interface FiguresOut {
  readonly splices: readonly XmlSplice[];
  /** What is done to the part's text once they are in it; null for nothing. */
  readonly then: ((xml: string) => string) | null;
  /** What its workbook takes; null where it has none or none of it changes. */
  readonly book: { readonly part: PartName; readonly cells: readonly BookCell[]; readonly moves: readonly BlockMove[] } | null;
}

/** Whether the figures are those the chart has, name for name and point for point. */
const unchanged = (read: ChartRead, { categories, series }: Figures): boolean =>
  categories === null && series.length === read.series.length && series.every((s, i) => s.from === i && s.stays === true && s.x === undefined && s.name === null);

/** Whether a scatter's series are each drawn at x values of its own, and not all at those of one line of cells. */
export const ownX = (read: ChartRead): boolean =>
  read.plots[0]?.local === "scatterChart" && read.series.some((s) => s.categories.ref !== read.series[0]?.categories.ref);

/**
 * The cells that hold the figures of a chart that keeps its shape, each series in the cells it is read from, wherever
 * they stand; null where a series comes, goes or moves, or has another count of points.
 */
function ownCells(read: ChartRead, book: WorkbookModel, { categories, series }: Figures): BookCell[] | null {
  if (series.length !== read.series.length || series.some((s, i) => s.from !== i)) return null;
  const at = (ref: string | null, values: readonly (string | number | null)[]): BookCell[] | null =>
    ref !== null && refCells(book, ref)?.cells.length === values.length ? values.map((value, index) => ({ ref, index, value })) : null;
  const cats = read.series[0]?.categories;
  const shared = cats !== undefined && cats.kind !== "multi" && read.series.every((s) => s.categories.ref === cats.ref);
  const all = [
    ...(categories === null ? [] : [shared ? at(cats.ref, categories) : null]),
    ...series.flatMap((s, i) => {
      const had = read.series[i];
      return [
        ...(s.name === null || had?.name?.from !== "cell" ? [] : [at(had.name.ref, [s.name])]),
        ...(s.x === undefined ? [] : [at(had?.categories.ref ?? null, s.x)]),
        ...(s.stays === true ? [] : [at(had?.values.ref ?? null, s.values)]),
      ];
    }),
  ];
  return all.some((x) => x === null) ? null : all.flatMap((x) => x ?? []);
}

/** Why other figures have no cells to go to where a series is read from none: from a name, or from cells that are gone. */
function noCells(read: ChartRead, { series }: Figures): NotWritten | null {
  const k = read.series.findIndex(({ values: { ref } }, i) => ref !== null && !parseA1(ref).ok && series.some((s) => s.from === i));
  const s = read.series[k];
  return s === undefined ? null : kept("cells", `the values of "${s.name?.text ?? `Series ${k + 1}`}" are read from ${s.values.ref}, which names no line of cells`);
}

/** The references the part names after the change, null where it keeps those it has; and what the workbook takes. */
interface Placed {
  readonly refs: Refs | null;
  readonly book: FiguresOut["book"];
}
const refsAlone = (b: Block, f: Figures): Refs => refsAfter(b, pointsAfter(b, f.categories, f.series), linesAfter(b, f.series.length, null));

/** Where the figures go: into the block its workbook holds, into the cells they came from, or into its caches alone. */
function placed({ doc, part, read, figures, program, over }: FiguresIn): Placed | NotWritten {
  const src = figuresSource(doc, part, read);
  if (src.kind === "linked" && read.autoUpdate) return kept("linked", `its data is linked to ${src.target}, which ${program} reloads`);
  const own = ownX(read) ? "each of its series has x values of its own" : blockOf(read);
  if (src.kind !== "embedded" && (src.kind !== "apart" || over === true))
    return { refs: typeof own === "string" ? null : refsAlone(own, figures), book: null };
  if (src.kind !== "embedded") return kept("layout", typeof own === "string" ? own : "a series' values are not cells");
  const book = openEmbedded(doc, src.part);
  if (typeof book === "string") return kept("workbook", `its workbook: ${book}`);
  if (typeof own === "string") {
    const cells = ownCells(read, book.model, figures);
    return cells === null ? (noCells(read, figures) ?? kept("layout", own)) : { refs: null, book: { part: src.part, cells, moves: [] } };
  }
  const block = headed(own, book.model);
  const [n, lines] = [pointsAfter(block, figures.categories, figures.series), linesAfter(block, figures.series.length, book.model)];
  const room = madeRoom(block, book.model, n, lines);
  if (typeof room === "string") return kept("layout", `in its workbook ${room}`);
  const { cells, moves } = blockCells(block, book.model, figures.categories, figures.series, over);
  return { refs: refsAfter(block, n, lines), book: unchanged(read, figures) ? null : { part: src.part, cells: [...cells, ...room], moves } };
}

/** What else the part takes from its workbook than its figures: labels by the place of their series, and its title. */
interface TakenBeside {
  readonly labels: readonly (string | null | undefined)[];
  readonly title: string | undefined;
}

/** The same once the workbook takes `book`, and what this takes with the labels whose points stand otherwise. */
function placedBeside({ doc, part, tokens, read, figures }: FiguresIn, book: FiguresOut["book"]): TakenBeside & Pick<FiguresOut, "book"> {
  const opened = book === null ? null : openEmbedded(doc, book.part);
  const model = opened === null || typeof opened === "string" ? null : opened.model;
  const more: BookCell[] = [];
  const labels = figures.series.map(({ from, points }) => {
    const was = from === null ? undefined : read.series[from];
    const taken = was === undefined || points === undefined ? null : cellLabels(tokens, was.el);
    if (was === undefined || points === undefined || taken === null) return undefined;
    if (book === null || model === null) return null;
    const moved = labelCellsMoved(model, taken, { from: points, count: was.values.count }, book.cells);
    more.push(...(moved?.cells ?? []));
    return moved?.ref;
  });
  const ref = read.title?.from === "cell" ? read.title.ref : null;
  const at = (r: string, index: number): string | undefined => {
    const c = model === null ? undefined : refCells(model, r);
    return c == null ? undefined : `${c.sheet.key}|${c.cells[index]?.row}|${c.cells[index]?.col}`;
  };
  const said = ref === null ? undefined : book?.cells.findLast((c) => at(c.ref, c.index) === at(ref, 0))?.value;
  return { labels, title: said == null ? undefined : String(said), book: book === null ? null : { ...book, cells: [...book.cells, ...more] } };
}

/** What the chart part is written to hold: the figures, with the references the block gives or the ones it had. */
function dataOut({ read, figures, colours, labelFormat }: FiguresIn, refs: Refs | null, beside: TakenBeside): DataOut {
  return {
    colours,
    labelFormat,
    title: beside.title,
    categories: figures.categories,
    categoriesRef: refs?.categories ?? read.series[0]?.categories.ref ?? null,
    series: figures.series.map((s, i) => {
      const was = s.from === null ? undefined : read.series[s.from];
      return {
        from: s.from,
        name: s.name,
        nameRef: refs?.series[i]?.name ?? was?.name?.ref ?? null,
        values: s.values,
        ...(s.stays === undefined ? {} : { stays: s.stays }),
        x: s.x === undefined ? undefined : { ref: was?.categories.ref ?? null, points: s.x },
        format: s.format,
        points: s.points,
        labelCells: beside.labels[i],
        valuesRef: refs?.series[i]?.values ?? was?.values.ref ?? null,
      };
    }),
  };
}

type Points = readonly (string | number | null)[];
const goesBelow = (values: readonly Points[]): boolean =>
  values.some((v) => v.some((x) => typeof x === "number" && x < 0));

/** The categories' names put at the low end where a value first goes below zero: at the axis a bar runs over them. */
function namesClear(tokens: XmlTokens, read: ChartRead, figures: Figures): XmlSplice[] {
  const axis = categoryAxis(read);
  const first = goesBelow(figures.series.map((s) => s.values)) && !goesBelow(read.series.map((s) => s.values.points));
  return axis !== undefined && first && tickLabelsAt(tokens, axis.el) === "nextTo"
    ? [tickLabelSplice(tokens, axis.el, "low")]
    : [];
}

/** What gives a chart, of a kind that takes them (kindKept), these figures; or why it cannot have them. */
export function figuresWritten(x: FiguresIn): FiguresOut | NotWritten {
  const { doc, part, tokens, read, figures, ground } = x;
  const [plot] = read.plots;
  if (plot !== undefined && PIES.has(plot.local) && figures.series.length > Math.max(1, read.series.length))
    return kept("pie", `a ${plot.words} chart draws one series, and this would give it ${figures.series.length}`);
  if (plot?.local === "stockChart" && figures.series.length !== read.series.length)
    return kept("kind", `a stock chart draws ${read.series.length} series, and this would give it ${figures.series.length}`);
  const at = placed(x);
  if ("why" in at) return at;
  const beside = placedBeside(x, at.book);
  const splices = dataSplices(tokens, read, dataOut(x, at.refs, beside), paletteOf(doc, part, tokens), ground);
  if (typeof splices === "string") return kept("plots", splices);
  const fewer = read.series.some((_, i) => figures.series.every((s) => s.from !== i));
  const clear = x.clear === true ? namesClear(tokens, read, figures) : [];
  return { splices: [...splices, ...clear], then: read.plots.length > 1 && fewer ? withoutEmpty : null, book: beside.book };
}
