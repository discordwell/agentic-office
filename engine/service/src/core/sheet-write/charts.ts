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
  ChartStack,
  ChartTickLabels,
  PartName,
} from "@agentic-office/types";
import {
  catXml,
  labelFormatSplices,
  nameXml,
  newChartXml,
  seriesXml,
  stackSplices,
  valXml,
  xValXml,
  yValXml,
  type NewCategories,
  type NewChart,
  type NewSeries,
  type TakenLook,
} from "../charts/index.ts";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { setAxes } from "./chart-axes.ts";
import { nextPartName, XML_DECLARATION } from "../opc/edits.ts";
import { relationshipsOf } from "../opc/index.ts";
import { childNamed, childrenNamed, removal } from "../refs/sheet-xml.ts";
import type { ChartModel, SheetModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { CHART, XDR } from "../sml/strict.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cellPrefix } from "./rows.ts";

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
  /** undefined: the writer's default, a legend for more than one series and low labels for values below zero. */
  readonly legend?: ChartLegendAt | null;
  readonly tickLabels?: ChartTickLabels;
  /** A bar chart's end for its first category; undefined: the top. */
  readonly firstAt?: ChartFirstAt;
  /** Its series one on another; null: side by side. */
  readonly stack: ChartStack | null;
  /** The look of the workbook's chart nearest it, where the workbook holds one. */
  readonly like?: TakenLook;
}
/** Where a batch's new charts go: the part names earlier ops took, the drawings it makes, and the book's theme. */
export interface ChartRoom {
  readonly used: string[];
  readonly fresh: FreshDrawings;
  readonly themed: boolean;
}
/** A worksheet row's height when the sheet states none: 15 points. */
const ROW_EMU = 190_500;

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
function anchorXml(at: Area, id: number, rid: string): string {
  const corner = (col: number, row: number) =>
    `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
  return (
    `<xdr:twoCellAnchor xmlns:xdr="${XDR}" xmlns:a="${A}" editAs="oneCell"><xdr:from>${corner(at.left - 1, at.top - 1)}</xdr:from><xdr:to>${corner(at.right, at.bottom)}</xdr:to>` +
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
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

/** The drawings a batch makes for sheets that had none, by sheet part, with the frames they hold so far. */
export type FreshDrawings = Map<PartName, { readonly name: PartName; readonly frames: string[] }>;

/** Each new drawing written whole, once every chart of the batch has its frame. */
export function writeDrawings(plan: PartPlan, fresh: FreshDrawings): void {
  for (const d of fresh.values())
    plan.add(
      d.name,
      `${XML_DECLARATION}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${d.frames.join("")}</xdr:wsDr>`,
      DRAWING_TYPE,
    );
}

/** A new chart on `sheet` over the cells of `at`; `used` holds the part names earlier ops took. Its part. */
export function addChart(
  plan: PartPlan,
  sheet: SheetModel,
  spec: ChartSpec,
  at: Area,
  room: ChartRoom,
): PartName {
  const { used, fresh } = room;
  if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part`);
  const part = nextPartName(plan.doc, "/xl/charts/", "chart", "xml", used);
  used.push(part);
  const drawing = relOfType(relationshipsOf(plan.doc, sheet.part), "drawing")?.part ?? null;
  if (drawing === null) {
    let made = fresh.get(sheet.part);
    if (made === undefined) {
      made = { name: nextPartName(plan.doc, "/xl/drawings/", "drawing", "xml", used), frames: [] };
      used.push(made.name);
      fresh.set(sheet.part, made);
      const t = plan.tokens(sheet.part);
      const sid = plan.relate(sheet.part, relType("drawing"), { part: made.name });
      const slot = drawingSlot(t);
      plan.splice(sheet.part, {
        from: slot,
        to: slot,
        text: `<${cellPrefix(t)}drawing xmlns:r="${R}" r:id="${sid}"/>`,
      });
    }
    const rid = plan.relate(made.name, relType("chart"), { part });
    made.frames.push(anchorXml(at, made.frames.length + 2, rid));
  } else {
    const t = plan.tokens(drawing);
    const rid = plan.relate(drawing, relType("chart"), { part });
    const end = t.start[t.pair[t.root] ?? t.root] ?? t.source.length;
    plan.splice(drawing, { from: end, to: end, text: anchorXml(at, topId(t) + 1, rid) });
  }
  const height = (at.bottom - at.top + 1) * ROW_EMU;
  const { legend, ...rest } = spec;
  const legendAt = legend === undefined ? {} : { legendAt: legend };
  plan.add(
    part,
    newChartXml({ ...rest, ...legendAt, height, book: null, themed: room.themed }),
    CHART_TYPE,
  );
  return part;
}

/** What an edit sets; undefined keeps it. categories applies to every series. */
export interface ChartEdit extends ChartLookIn {
  readonly title?: string | null;
  readonly categories?: NewCategories | null;
  readonly series?: readonly NewSeries[];
  readonly axes?: { readonly categories?: string | null; readonly values?: string | null };
  readonly numberFormat?: string | null;
}
const prefixOf = (t: XmlTokens, el: number): string => {
  const name = tagName(t, el);
  return name.slice(0, name.length - localName(name).length);
};
/** The prefix the part's root binds to DrawingML, or null. */
const drawingPrefix = (t: XmlTokens): string | null => {
  const a = attributesOf(t, t.root).find((x) => x.name.startsWith("xmlns:") && x.raw === A);
  return a === undefined ? null : `${a.name.slice("xmlns:".length)}:`;
};
const titleXml = (p: string, title: string): string =>
  `<${p}title xmlns:a="${A}"><${p}tx><${p}rich><a:bodyPr/><a:p><a:r><a:t>${escapeText(title)}</a:t></a:r></a:p></${p}rich></${p}tx><${p}overlay val="0"/></${p}title>`;

/** A series' children that come after its name, in any chart type's order (ECMA-376 Part 1). */
const AFTER_NAME = [
  "spPr",
  "invertIfNegative",
  "marker",
  "explosion",
  "dPt",
  "dLbls",
  "trendline",
  "errBars",
  "cat",
  "val",
  "xVal",
  "yVal",
];

/** One existing series with its name, categories and values set; its other children, its look among them, kept. A
 * scatter's categories and values are its c:xVal and c:yVal. */
function rewriteSer(
  at: {
    readonly plan: PartPlan;
    readonly part: PartName;
    readonly t: XmlTokens;
    readonly p: string;
  },
  ser: number,
  scatter: boolean,
  s: NewSeries | undefined,
  cat: NewCategories | null | undefined,
): void {
  const { plan, part, t, p } = at;
  const put = (local: string, text: string, before: readonly string[]): void => {
    const old = childNamed(t, ser, local);
    if (old !== undefined) {
      plan.splice(part, { ...elementRange(t, old), text });
      return;
    }
    if (text === "") return;
    const next = childElements(t, ser).find((k) => before.includes(localName(tagName(t, k))));
    const to = next === undefined ? (t.start[t.pair[ser] ?? ser] ?? 0) : elementRange(t, next).from;
    plan.splice(part, { from: to, to, text });
  };
  const [catTag, valTag] = scatter ? ["xVal", "yVal"] : ["cat", "val"];
  if (s !== undefined) put("tx", nameXml(p, s.name), AFTER_NAME);
  if (cat !== undefined) put(catTag, scatter ? xValXml(p, cat) : catXml(p, cat), [valTag]);
  if (s !== undefined)
    put(valTag, scatter ? yValXml(p, s.values) : valXml(p, s.values), [
      "shape",
      "smooth",
      "extLst",
    ]);
}

/** The chart's title set, or taken off for null; autoTitleDeleted kept in step. */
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
  if (old !== undefined) plan.splice(part, { ...elementRange(t, old), text });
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

/**
 * The chart's legend at `at`, or taken off for null, as Excel's Legend choice does: an old legend keeps its entries,
 * overlay and text, and a new one goes after the plot area (ECMA-376 Part 1).
 */
function setLegend(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  c: number,
  at: ChartLegendAt | null,
): void {
  const p = prefixOf(t, t.root);
  const old = childNamed(t, c, "legend");
  if (at === null) {
    if (old !== undefined) plan.splice(part, removal(t, old));
    return;
  }
  const pos = `<${p}legendPos val="${at}"/>`;
  const whole = `<${p}legend>${pos}<${p}overlay val="0"/></${p}legend>`;
  const was = old === undefined ? undefined : childNamed(t, old, "legendPos");
  if (was !== undefined) plan.splice(part, { ...elementRange(t, was), text: pos });
  else if (old !== undefined && t.pair[old] !== old) {
    const from = t.start[old + 1] ?? 0;
    plan.splice(part, { from, to: from, text: pos });
  } else if (old !== undefined) plan.splice(part, { ...elementRange(t, old), text: whole });
  else {
    const area = childNamed(t, c, "plotArea");
    const from = area === undefined ? (t.start[c + 1] ?? 0) : elementRange(t, area).to;
    plan.splice(part, { from, to: from, text: whole });
  }
}

/** The plot's series as `e` says: each rewritten, series past the old count added, fewer cut. */
function setSeries(
  plan: PartPlan,
  part: PartName,
  t: XmlTokens,
  plot: number,
  kind: ChartKind,
  e: ChartEdit,
  themed: boolean,
): void {
  const p = prefixOf(t, t.root);
  const sers = childrenNamed(t, plot, "ser");
  const want = e.series ?? null;
  for (const [i, ser] of sers.entries()) {
    if (want !== null && i >= want.length) plan.splice(part, removal(t, ser));
    else rewriteSer({ plan, part, t, p }, ser, kind === "scatter", want?.[i], e.categories);
  }
  if (want === null || want.length <= sers.length) return;
  const last = sers.at(-1);
  const at = last === undefined ? (t.start[plot + 1] ?? 0) : elementRange(t, last).to;
  const cat = e.categories === undefined ? null : e.categories;
  const added = want
    .slice(sers.length)
    .map((s, k) => seriesXml(kind, sers.length + k, s, cat, { themed, p, a: drawingPrefix(t) }))
    .join("");
  plan.splice(part, { from: at, to: at, text: added });
}

/** The chart's title, series, axes, value format, legend and stacking as `e` says, written into its part; a series it
 * adds is in the book's colours. */
export function editChart(
  plan: PartPlan,
  chart: ChartModel,
  kind: ChartKind,
  e: ChartEdit,
  themed: boolean,
): void {
  const t = plan.tokens(chart.part);
  const c = childNamed(t, t.root, "chart");
  const area = c === undefined ? undefined : childNamed(t, c, "plotArea");
  const plot =
    area === undefined
      ? undefined
      : childElements(t, area).find((k) => localName(tagName(t, k)).endsWith("Chart"));
  if (c === undefined || plot === undefined) throw new Error(`${chart.part} has no plot to edit`);
  if (e.title !== undefined) setTitle(plan, chart.part, t, c, e.title);
  setSeries(plan, chart.part, t, plot, kind, e, themed);
  if (area !== undefined) setAxes(plan, chart.part, t, area, e, themed);
  if (e.numberFormat !== undefined) {
    // The labels of a series setSeries cuts go with it.
    const sers = childrenNamed(t, plot, "ser");
    const stays = e.series === undefined ? sers : sers.slice(0, e.series.length);
    for (const s of labelFormatSplices(t, [plot, ...stays], e.numberFormat))
      plan.splice(chart.part, s);
  }
  if (e.legend !== undefined) setLegend(plan, chart.part, t, c, e.legend);
  if (e.stack !== undefined)
    for (const s of stackSplices(t, plot, e.stack)) plan.splice(chart.part, s);
}

/** The chart's frame out of its drawing and its relationship dropped: build() then removes the parts only it reached. */
export function deleteChart(plan: PartPlan, chart: ChartModel): void {
  const t = plan.tokens(chart.drawing);
  const frames = childElements(t, t.root).filter((k) => {
    const end = t.pair[k] ?? k;
    for (let j = k; j <= end; j++)
      if (
        localName(tagName(t, j)) === "chart" &&
        attributesOf(t, j).some((a) => localName(a.name) === "id" && a.raw === chart.rid)
      )
        return true;
    return false;
  });
  for (const f of frames) plan.splice(chart.drawing, removal(t, f));
  plan.unrelate(chart.drawing, chart.rid);
}
