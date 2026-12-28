// Charts on a worksheet (ECMA-376 Part 1), written through the one package writer the decks use (deck-write/parts.ts):
// a new chart is a chart part (core/charts/new.ts, the decks' writer too), a frame anchored on the sheet's drawing (a
// new drawing part when the sheet has none), and their relationships and content types; a changed chart has its title
// and its series' references rewritten in place, each with a cache of the cells' values now, so a reader that draws
// from the cache shows the same, and its legend set in place; a deleted chart's frame goes, and with it every part
// only it reached.
import type {
  Area,
  ChartFirstAt,
  ChartKind,
  ChartLegendAt,
  ChartLookIn,
  ChartSeriesPlace,
  ChartStack,
  ChartTickLabels,
  PartName,
} from "@agentic-office/types";
import {
  axisFormatSplice,
  EMU_PT,
  groundSplices,
  hourAxisSplices,
  labelFormatSplices,
  labelsFitted,
  dressed,
  legendSplices,
  newChartXml,
  OFFICE_GROUND,
  onFirst,
  placesOf,
  placeSeries,
  paintOf,
  seriesInked,
  stackSplices,
  titleWords,
  valueFormatsOf,
  valueLabelSplices,
  freshPlaces,
  paletteOf,
  readChart,
  type ChartRead,
  type Frame,
  type Ground,
  type NewCategories,
  type NewChart,
  type LooksBy,
  type NewSeries,
  type TakenLook,
} from "../charts/index.ts";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { appendToRoot, nextPartName, XML_DECLARATION } from "../opc/edits.ts";
import { relationshipsOf } from "../opc/index.ts";
import { columnPoints } from "../printing/measure.ts";
import { childNamed } from "../refs/sheet-xml.ts";
import type { ChartModel, SheetModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { CHART, XDR } from "../sml/strict.ts";
import { attributesOf, childElements, elementRange, localName, prefixBeside, tagName } from "../xml/access.ts";
import { escapeAttribute, escapeText } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { setAxes } from "./chart-axes.ts";
import { prefixOf, seriesFrom, seriesSplices } from "./chart-series.ts";
import { relElement } from "./rows.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml";
/** CT_Worksheet's children that come after <drawing>. */
const AFTER_DRAWING = [
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
];

/** What a new chart draws: its references and their values now (core/charts/new.ts writes the part). */
export interface ChartSpec {
  readonly kind: ChartKind;
  readonly title: string | null;
  readonly categories: NewCategories | null;
  readonly series: readonly NewSeries[];
  readonly axes: NonNullable<NewChart["axes"]>;
  readonly numberFormat: string | null;
  /** The categories drawn in the accent colour, the rest grey; [] for none. */
  readonly marked: readonly number[];
  readonly labels: boolean;
  readonly alt: string | null;
  /** undefined: the writer's default, a legend for more than one series and low labels for values below zero. */
  readonly legend?: ChartLegendAt | null;
  readonly tickLabels?: ChartTickLabels;
  /** A bar chart's end for its first category; undefined: the top. */
  readonly firstAt?: ChartFirstAt;
  /** Its series one on another; null: side by side. */
  readonly stack: ChartStack | null;
  readonly given: Given;
  /** The look of the workbook's chart nearest it, where the workbook holds one. */
  readonly like?: TakenLook;
}
/** What a chart is given once its data stands: its series' places, colours and labels, its gridlines, ends and titles. */
export type Given = Pick<ChartLookIn, "places" | "seriesColours" | "seriesLabels" | "dress">;

function give(plan: PartPlan, part: PartName, { places, seriesColours, seriesLabels, dress }: Given, themed: boolean): void {
  if (places !== undefined) plan.reshape(part, (xml) => placeSeries(xml, places));
  // A theme's colour has no name in a workbook with no theme: it goes by value, as Office has it.
  const inks = seriesColours?.map((c) => (themed || c === null ? c : (OFFICE_GROUND.colour(c) ?? c)));
  if (inks !== undefined) plan.reshape(part, (xml) => seriesInked(xml, inks));
  if (dress === undefined && seriesLabels === undefined) return;
  const all = { ...dress, ...(seriesLabels === undefined ? {} : { labels: seriesLabels }) };
  plan.reshape(part, (xml) => dressed(xml, all, { paint: paintOf(themed), themed }));
}

/** New value labels drawn no larger than their bars leave room for in the frame (charts/label-room.ts). */
function fitLabels(plan: PartPlan, part: PartName, { labels, seriesLabels }: Pick<ChartLookIn, "labels" | "seriesLabels">, frame: Frame | null): void {
  if (frame !== null && (labels === true || seriesLabels?.includes(true) === true)) plan.reshape(part, (xml) => labelsFitted(xml, frame));
}

/** Where a batch's new charts go: the part names earlier ops took, the drawings it makes, and the book's theme. */
export interface ChartRoom {
  readonly used: string[];
  readonly drawings: Drawings;
  readonly themed: boolean;
  readonly ground: Ground;
}
/** A worksheet row's height, in points, when the sheet states none. */
const ROW_PT = 15;

/** The largest cNvPr id of a drawing, so a new frame takes the next. */
function topId(t: XmlTokens): number {
  let top = 0;
  for (let i = 0; i < t.count; i++) {
    if (localName(tagName(t, i)) !== "cNvPr") continue;
    const id = attributesOf(t, i).find((a) => a.name === "id");
    if (id !== undefined && /^\d+$/u.test(id.raw)) top = Math.max(top, Number(id.raw));
  }
  return top;
}

/** A frame over the cells of `at` that shows the chart its relationship `rid` names, its namespaces its own. */
function anchorXml(at: Area, id: number, rid: string, alt: string | null): string {
  const descr = alt === null ? "" : ` descr="${escapeAttribute(alt, '"')}"`;
  const corner = (col: number, row: number) =>
    `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
  return (
    `<xdr:twoCellAnchor xmlns:xdr="${XDR}" xmlns:a="${A}" editAs="oneCell"><xdr:from>${corner(at.left - 1, at.top - 1)}</xdr:from><xdr:to>${corner(at.right, at.bottom)}</xdr:to>` +
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"${descr}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
    `<a:graphic><a:graphicData uri="${CHART}"><c:chart xmlns:c="${CHART}" xmlns:r="${R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
  );
}

/** Where a new <drawing> goes in the sheet part: before the first child CT_Worksheet puts after it. */
function drawingSlot(t: XmlTokens): number {
  const after = childElements(t, t.root).find((k) =>
    AFTER_DRAWING.includes(localName(tagName(t, k))),
  );
  return after === undefined
    ? (t.start[t.pair[t.root] ?? t.root] ?? t.source.length)
    : elementRange(t, after).from;
}

/** The drawings a batch puts charts in, by sheet part, with the frames it adds to each. */
export type Drawings = Map<
  PartName,
  { readonly name: PartName; readonly made: boolean; readonly top: number; readonly frames: string[] }
>;

/** Each drawing written once every chart of the batch has its frame: a new one whole, one that stands added to. */
export function writeDrawings(plan: PartPlan, drawings: Drawings): void {
  for (const { name, made, frames } of drawings.values())
    if (made)
      plan.add(
        name,
        `${XML_DECLARATION}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${frames.join("")}</xdr:wsDr>`,
        DRAWING_TYPE,
      );
    else plan.splice(name, appendToRoot(plan.tokens(name), frames.join("")));
}

/** The drawing the sheet's charts go in: the one it has, else a new one its part names. */
export function drawingOf(plan: PartPlan, part: PartName, { used, drawings }: Pick<ChartRoom, "used" | "drawings">): NonNullable<ReturnType<Drawings["get"]>> {
  const held = drawings.get(part);
  if (held !== undefined) return held;
  const standing = relOfType(relationshipsOf(plan.doc, part), "drawing")?.part ?? null;
  const name = standing ?? nextPartName(plan.doc, "/xl/drawings/", "drawing", "xml", used);
  const made = standing === null;
  const d = { name, made, top: Math.max(1, made ? 0 : topId(plan.tokens(name))), frames: [] };
  drawings.set(part, d);
  if (!made) return d;
  used.push(name);
  const t = plan.tokens(part);
  const rid = plan.relate(part, relType("drawing"), { part: name });
  const slot = drawingSlot(t);
  plan.splice(part, { from: slot, to: slot, text: relElement(t, "drawing", rid) });
  return d;
}

/** The frame over the cells of `at`, in points. */
export function frameOf(sheet: SheetModel, at: Area): Frame {
  let [w, h] = [0, 0];
  for (let col = at.left; col <= at.right; col++) w += columnPoints(sheet, col);
  for (let row = at.top; row <= at.bottom; row++) h += sheet.rows.get(row)?.hidden === true ? 0 : (sheet.rows.get(row)?.size ?? ROW_PT);
  return { w, h };
}

/** A new chart's part, in `frame`, before its series' places, colours and labels are given (`give`). */
export function chartXml(spec: ChartSpec, frame: Frame, room: Pick<ChartRoom, "themed" | "ground">): string {
  const { legend, alt: _, given: __, ...rest } = spec;
  const legendAt = legend === undefined ? {} : { legendAt: legend };
  const xml = newChartXml({ ...rest, ...legendAt, height: frame.h * EMU_PT, book: null, themed: room.themed, ground: room.ground });
  return labelsFitted(xml, frame);
}

/** A new chart on `sheet` over the cells of `at`; `used` holds the part names earlier ops took. Its part. */
export function addChart(
  plan: PartPlan,
  sheet: SheetModel,
  spec: ChartSpec,
  at: Area,
  room: ChartRoom,
): PartName {
  const { used } = room;
  if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part`);
  const part = nextPartName(plan.doc, "/xl/charts/", "chart", "xml", used);
  used.push(part);
  const d = drawingOf(plan, sheet.part, room);
  const rid = plan.relate(d.name, relType("chart"), { part });
  d.frames.push(anchorXml(at, d.top + d.frames.length + 1, rid, spec.alt));
  const frame = frameOf(sheet, at);
  plan.add(part, chartXml(spec, frame, room), CHART_TYPE);
  give(plan, part, spec.given, room.themed);
  fitLabels(plan, part, spec.given, frame);
  return part;
}

/** What an edit sets; undefined keeps it. categories applies to every series. */
export interface ChartEdit extends ChartLookIn {
  readonly title?: string | null;
  readonly categories?: NewCategories | null;
  readonly series?: readonly NewSeries[];
  readonly axes?: { readonly categories?: string | null; readonly values?: string | null };
  readonly numberFormat?: string | null;
  /** Its frame after the edit; null where no cells hold it. */
  readonly frame?: Frame | null;
}
const titleXml = (p: string, title: string): string => {
  const a = prefixBeside(p, "a");
  return `<${p}title xmlns:${a}="${A}"><${p}tx><${p}rich><${a}:bodyPr/><${a}:p><${a}:r><${a}:t>${escapeText(title)}</${a}:t></${a}:r></${a}:p></${p}rich></${p}tx><${p}overlay val="0"/></${p}title>`;
};

/** The chart's title set, one that stands in its own look, or taken off for null; autoTitleDeleted kept in step. */
function setTitle(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  c: number,
  title: string | null,
): void {
  const p = prefixOf(t, t.root);
  const old = childNamed(t, c, "title");
  const text = title === null ? "" : titleXml(p, title);
  const words = old === undefined || title === null ? null : titleWords(t, old, title);
  if (words !== null) for (const s of words) plan.splice(part, s);
  else if (old !== undefined) plan.splice(part, { ...elementRange(t, old), text });
  else if (text !== "") {
    const at = t.start[c + 1] ?? 0;
    plan.splice(part, { from: at, to: at, text });
  }
  const deleted = childNamed(t, c, "autoTitleDeleted");
  if (deleted !== undefined)
    plan.splice(part, {
      ...elementRange(t, deleted),
      text: `<${p}autoTitleDeleted val="${title === null ? 1 : 0}"/>`,
    });
}

/** The plot a chart's stacking is set on and a series added to it goes in: of its own kind, where it combines more. */
function homePlot(t: XmlTokens, read: ChartRead, kind: ChartKind): number | undefined {
  const at = placesOf(t, read)?.findIndex((x) => x.as === kind) ?? -1;
  return read.plots[read.series[at]?.plot ?? 0]?.el;
}

/** The chart's title, series, axes, value format, legend and stacking as `e` says, written into its part; a series it
 * adds is in the book's colours. What its series' looks went by is returned, null where each stayed at its place. */
export function editChart(
  plan: PartPlan,
  chart: ChartModel,
  kind: ChartKind,
  e: ChartEdit,
  { themed, ground: under }: Pick<ChartRoom, "themed" | "ground">,
): LooksBy | null {
  const t = plan.tokens(chart.part);
  const c = childNamed(t, t.root, "chart");
  const area = c === undefined ? undefined : childNamed(t, c, "plotArea");
  const read = readChart(t);
  const plot = homePlot(t, read, chart.kind ?? kind);
  if (c === undefined || plot === undefined) throw new Error(`${chart.part} has no plot to edit`);
  if (e.title !== undefined) setTitle(plan, chart.part, t, c, e.title);
  const code = e.numberFormat === undefined ? (read.ex ? null : valueFormatsOf(t, read).axis) : e.numberFormat;
  const stack = e.stack === undefined ? chart.stack : e.stack;
  const labels = { labels: e.labels ?? chart.labelled, numberFormat: code, stack };
  const sers = read.series.map((x) => x.el);
  const { from, looks } = seriesFrom(t, sers, e.series);
  // What a series the edit takes out holds goes with it.
  const stays = from.flatMap((i) => (i === null ? [] : (sers[i] ?? [])));
  const plots = read.plots.map((x) => x.el);
  const first = onFirst(t, read);
  const within = (el: number): number[] => stays.filter((ser) => t.parent[ser] === el);
  if (area !== undefined) setAxes(plan, chart.part, t, area, e, themed);
  const inside = (el: number): boolean => localName(tagName(t, el)) === "areaChart" || (el === plot && stack !== null);
  const ground = e.stack != null && chart.stack === null && kind !== "area" && e.labels === undefined;
  const plotted = [
    ...(e.numberFormat === undefined ? [] : labelFormatSplices(t, [...plots, ...stays].filter((el) => first.has(el)), e.numberFormat)),
    ...(e.labels === undefined
      ? []
      : plots.flatMap((el) => valueLabelSplices(t, el, within(el), e.labels === true, { code, inside: inside(el), themed }))),
    ...(ground ? groundSplices(t, [plot, ...within(plot)], themed) : []),
    ...(e.stack === undefined ? [] : stackSplices(t, plot, e.stack, within(plot))),
  ];
  const palette = paletteOf(plan.doc, chart.part, t);
  const fresh = (n: number): number[] => freshPlaces(t, sers, n, { palette, ground: under });
  for (const s of seriesSplices(t, { plot, sers, from }, e, { kind, themed, labels, fresh }, plotted))
    plan.splice(chart.part, s);
  const across = read.axes.find((a) => a.kind === "category" || a.kind === "date");
  if (e.categories?.formatCode !== undefined && across?.format?.linked === true && kind !== "scatter")
    plan.splice(chart.part, axisFormatSplice(t, across.el, null, e.categories.formatCode));
  if (e.categories?.hours === true) for (const s of hourAxisSplices(t, read)) plan.splice(chart.part, s);
  if (e.legend !== undefined) for (const s of legendSplices(t, e.legend)) plan.splice(chart.part, s);
  give(plan, chart.part, e, themed);
  fitLabels(plan, chart.part, e, e.frame ?? null);
  return looks;
}
