// A sheet's charts (ECMA-376 Part 1): each chart frame of the sheet's drawing, in the drawing's order, with the cells
// its anchor spans, its plot, its title, each series' references, its legend, where its category labels sit and the
// number format it draws its values in. The core edits a chart with one plot of bars, columns, lines, areas, a pie or a
// scatter whose every series takes its values from cells; any other chart is read and kept as it is, with the reason.
// The chart part itself stays a kept part (kept.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { parseA1, type Area, type AxisEnds, type ChartKind, type PartName } from "@agentic-office/types";
// read.ts and model.ts, not the index: core/charts/data.ts reads workbooks through sml/index.ts.
import { valueFormatsOf } from "../charts/format.ts";
import type { ChartAxis, ChartPoints, ChartRead, ChartText } from "../charts/model.ts";
import { ownColour } from "../charts/colours.ts";
import { OFFICE_GROUND } from "../charts/paint.ts";
import { kindOfPlaces, placesOf, secondValueAxis } from "../charts/combine.ts";
import { gridlinesOf } from "../charts/dress.ts";
import { firstAtOf } from "../charts/first-at.ts";
import { readChart } from "../charts/read.ts";
import { labelledSeries } from "../charts/series-labels.ts";
import { idxOf } from "../charts/series-look.ts";
import { mainDocumentPart, partXml, relationshipsOf } from "../opc/index.ts";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { relOfType } from "./book-parts.ts";
import type { ChartModel, ChartSeriesModel, FrameSize } from "./chart-model.ts";
import { CHART, XDR } from "./strict.ts";
import { attr, descendants, int, isEl, kid, relId } from "./xml.ts";

const ANCHORS = ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"];
const EDITABLE: Readonly<Record<string, ChartKind | undefined>> = {
  lineChart: "line",
  pieChart: "pie",
  areaChart: "area",
  scatterChart: "scatter",
};

function tokens(doc: OpenDocument, part: PartName): XmlTokens | null {
  const r = partXml(doc, part);
  return r?.ok === true ? r.xml.tokens : null;
}

interface Corner {
  /** The cell it lies in, from 1. */
  readonly row: number;
  readonly col: number;
  /** It lies on that cell's top or left edge: no offset into the cell. */
  readonly onTop: boolean;
  readonly onLeft: boolean;
}

function corner(t: XmlTokens, el: number | undefined): Corner | null {
  const at = (name: string): number | null => {
    const k = el === undefined ? undefined : kid(t, el, name, XDR);
    return k === undefined ? null : int(textContent(t, k));
  };
  const [c, r] = [at("col"), at("row")];
  return c === null || r === null
    ? null
    : {
        row: r + 1,
        col: c + 1,
        onTop: (at("rowOff") ?? 0) === 0,
        onLeft: (at("colOff") ?? 0) === 0,
      };
}

/**
 * The cells an anchor spans, from 1. A frame whose end corner lies on a cell's top left edge ends on the cell before,
 * as ao writes a frame over whole cells: read as that cell, an unchanged chart line would grow by a row and a column
 * at each save that writes it again.
 */
function areaOf(t: XmlTokens, anchor: number): Area | null {
  const from = corner(t, kid(t, anchor, "from", XDR));
  const to = isEl(t, anchor, "twoCellAnchor", XDR) ? corner(t, kid(t, anchor, "to", XDR)) : from;
  if (from === null || to === null) return null;
  const end = to === from ? null : to;
  return {
    top: from.row,
    left: from.col,
    bottom: end === null ? from.row : Math.max(from.row, end.onTop ? end.row - 1 : end.row),
    right: end === null ? from.col : Math.max(from.col, end.onLeft ? end.col - 1 : end.col),
  };
}

const EMU_PER_PT = 12700;

/** How far a frame that one corner and a size hold reaches; undefined for one two corners hold, or one on no cell. */
function sizeOf(t: XmlTokens, anchor: number): FrameSize | undefined {
  const [from, ext] = [kid(t, anchor, "from", XDR), kid(t, anchor, "ext", XDR)];
  if (from === undefined || ext === undefined || !isEl(t, anchor, "oneCellAnchor", XDR)) return undefined;
  const off = (name: string): number => {
    const k = kid(t, from, name, XDR);
    return k === undefined ? 0 : (int(textContent(t, k)) ?? 0);
  };
  const of = (name: string): number => int(attr(t, ext, name) ?? "") ?? 0;
  return { right: (off("colOff") + of("cx")) / EMU_PER_PT, down: (off("rowOff") + of("cy")) / EMU_PER_PT };
}

/** A text's cell reference, else its typed text in quotes; null for none. */
const textRef = (x: ChartText | null): string | null =>
  x === null ? null : (x.ref ?? `"${x.text}"`);
/**
 * A series name's cell reference, else its typed text in quotes. A reference to no cell, as a defined name, reads as
 * the text it shows, in quotes: its cached text, else the reference's own words.
 */
const nameRef = (x: ChartText | null): string | null =>
  x?.ref == null || parseA1(x.ref).ok
    ? textRef(x)
    : `"${x.text === "" ? x.ref : x.text}"`;
/** Points' cell reference, else the first typed point in quotes; null for none. */
const pointsRef = (p: ChartPoints): string | null =>
  p.ref ?? (p.literal ? `"${String(p.points[0] ?? "")}"` : null);

function kindOf(t: XmlTokens, plot: number): ChartKind | null {
  const local = localName(tagName(t, plot));
  if (local === "barChart") {
    const dir = kid(t, plot, "barDir", CHART);
    return (dir === undefined ? undefined : attr(t, dir, "val")) === "bar" ? "bar" : "column";
  }
  return EDITABLE[local] ?? null;
}

/** "scatterChart" as "scatter chart", "bar3DChart" as "3-D bar chart". */
const spoken = (plot: string): string => {
  const name = plot.replace(/Chart$/u, "");
  return name.endsWith("3D") ? `3-D ${name.slice(0, -2)} chart` : `${name} chart`;
};

/** Why the core keeps a chart as it is; null when it edits it. */
function keptWhy(
  plots: readonly string[],
  kind: ChartKind | null,
  series: readonly ChartSeriesModel[],
): string | null {
  if (plots.length === 0) return "it has no plot this version reads";
  if (plots.length > 1 && kind === null) return `it combines ${plots.length} chart types`;
  if (kind === null)
    return `this version edits bar, column, line, area, pie and scatter charts, not a ${spoken(plots[0] ?? "")}`;
  if (series.some((s) => s.values === null || s.values.startsWith('"')))
    return "a series holds typed values, not cells";
  return null;
}

type Frame = Pick<ChartModel, "n" | "drawing" | "rid" | "at" | "size" | "alt">;

/** The chart's part read through core/charts, the one chart reader, and whether the core edits it. */
function chartOf(doc: OpenDocument, part: PartName, frame: Frame, themed: boolean): ChartModel {
  const t = tokens(doc, part);
  const c = t === null ? null : readChart(t);
  if (t === null || c === null || c.ex)
    return {
      ...frame,
      part,
      plots: [],
      kind: null,
      why: "its part does not read as a chart",
      title: null,
      series: [],
      looks: [],
      axes: null,
      places: null,
      secondTitle: null,
      gridlines: null,
      ends: null,
      secondEnds: null,
      legend: null,
      tickLabels: null,
      numberFormat: null,
      stack: null,
      firstAt: null,
      labelled: false,
    };
  const names = c.plots.map((x) => x.local);
  const [only, more] = c.plots;
  const places = placesOf(t, c);
  const kind = places !== null ? kindOfPlaces(places) : only !== undefined && more === undefined ? kindOf(t, only.el) : null;
  const labelled = labelledSeries(t, c);
  const series = c.series.map((x) => ({
    name: nameRef(x.name),
    categories: pointsRef(x.categories),
    values: pointsRef(x.values),
  }));
  const looks = c.series.map((x, i) => ({ labels: labelled[i] === true, colour: kind === "pie" ? null : colourOf(t, x.el, i, themed) }));
  const title = c.title === null ? null : c.title.from === "rich" ? c.title.text : textRef(c.title);
  const axisTitle = (k: readonly string[]): string | null =>
    c.axes.find((a) => k.includes(a.kind))?.title?.text ?? null;
  const second = more === undefined ? null : secondValueAxis(t, c);
  const value = c.axes.find((a) => a.kind === "value" && a !== second);
  const up = value?.title?.text ?? null;
  const across = axisTitle(["category", "date"]);
  const axes = across === null && up === null ? null : { categories: across, values: up };
  const why = keptWhy(names, kind, series);
  const look = {
    legend: c.legend,
    tickLabels: labelsOf(t, c.axes),
    numberFormat: formatOf(t, c, kind),
    stack: kind === null ? null : (c.plots.find((x) => x.stack !== null)?.stack ?? null),
    firstAt: kind === "bar" ? firstAtOf(t, c) : null,
    labelled: labelled.length > 0 && labelled.every((on) => on),
    gridlines: gridlinesOf(t, c),
    ends: endsIn(value),
    secondEnds: endsIn(second),
  };
  const secondTitle = second?.title?.text ?? null;
  return { ...frame, part, plots: names, kind, why, title, series, looks, axes, places, secondTitle, ...look };
}

const endsIn = (a: ChartAxis | null | undefined): AxisEnds | null => (a == null ? null : { min: a.min, max: a.max });

/** The colour a series states, by a name a line may give it; null for none, one of its own making, or its place's own. */
function colourOf(t: XmlTokens, ser: number, at: number, themed: boolean): string | null {
  const name = ownColour(t, ser)?.name ?? "";
  const place = `accent${(idxOf(t, ser, at) % 6) + 1}`;
  // A workbook with no theme draws a place's colour by value, as Office has it.
  const own = name === place || (!themed && name === OFFICE_GROUND.colour(place));
  return !own && /^(?:[0-9A-F]{6}|[a-z]+\d)$/u.test(name) ? name : null;
}

/** The code the chart draws its values in; null for General, and for a pie, whose edit takes none. */
function formatOf(t: XmlTokens, c: ChartRead, kind: ChartKind | null): string | null {
  const f = valueFormatsOf(t, c);
  const code = f.axis ?? f.labels ?? f.own;
  return code === "General" || kind === "pie" ? null : code;
}

/** Where the labels of the axis across sit: the category or date axis, else a scatter's x axis. */
function labelsOf(t: XmlTokens, axes: ChartRead["axes"]): string | null {
  const pos = (el: number): string | undefined => {
    const p = kid(t, el, "axPos", CHART);
    return p === undefined ? undefined : attr(t, p, "val");
  };
  const across =
    axes.find((a) => a.kind === "category" || a.kind === "date") ??
    axes.find((a) => a.kind === "value" && (pos(a.el) === "b" || pos(a.el) === "t"));
  if (across === undefined) return null;
  const lbl = kid(t, across.el, "tickLblPos", CHART);
  return (lbl === undefined ? undefined : attr(t, lbl, "val")) ?? "nextTo";
}

/** Whether the workbook has a theme, whose colours its charts take. */
export const isThemed = (doc: OpenDocument): boolean => relOfType(relationshipsOf(doc, mainDocumentPart(doc)), "theme")?.part != null;

/** Every chart frame of the sheet part's drawing, numbered from 1 in the drawing's order. `themed`: as isThemed says. */
export function readCharts(doc: OpenDocument, sheetPart: PartName, themed: boolean): ChartModel[] {
  const drawing = relOfType(relationshipsOf(doc, sheetPart), "drawing")?.part;
  const t = drawing == null ? null : tokens(doc, drawing);
  if (drawing == null || t === null) return [];
  const rels = relationshipsOf(doc, drawing);
  const out: ChartModel[] = [];
  for (const i of childElements(t, t.root)) {
    const local = localName(tagName(t, i));
    if (!ANCHORS.includes(local) || !isEl(t, i, local, XDR)) continue;
    const ref = descendants(t, i, "chart", CHART)[0];
    const rid = ref === undefined ? undefined : relId(t, ref);
    const part = rid === undefined ? undefined : rels.find((r) => r.id === rid)?.part;
    if (part == null || rid === undefined) continue;
    const shape = descendants(t, i, "cNvPr", XDR)[0];
    const alt = (shape === undefined ? undefined : attr(t, shape, "descr")) ?? "";
    const size = sizeOf(t, i);
    const frame = { n: out.length + 1, drawing, rid, at: areaOf(t, i), ...(size === undefined ? {} : { size }), alt: alt === "" ? null : alt };
    out.push(chartOf(doc, part, frame, themed));
  }
  return out;
}

/** The cells each picture of the sheet part's drawing starts and ends in, with its size where one corner holds it. */
export function pictureFrames(doc: OpenDocument, sheetPart: PartName): Pick<ChartModel, "at" | "size">[] {
  const drawing = relOfType(relationshipsOf(doc, sheetPart), "drawing")?.part;
  const t = drawing == null ? null : tokens(doc, drawing);
  if (t === null) return [];
  return childElements(t, t.root).flatMap((i) => {
    if (!ANCHORS.includes(localName(tagName(t, i))) || kid(t, i, "pic", XDR) === undefined) return [];
    const size = sizeOf(t, i);
    return [{ at: areaOf(t, i), ...(size === undefined ? {} : { size }) }];
  });
}
