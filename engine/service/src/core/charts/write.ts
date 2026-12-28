// A chart part's data written again (ECMA-376 Part 1): each series it keeps has its name, categories and values
// rewritten in place with their references and caches, every other child (its look, its labels) kept; a series
// taken out is cut; a new one copies the look of the series it takes the place of, else of a kept one. Which colour
// each then draws in is series-look.ts's, and series in another order go there whole (series-order.ts). The caches
// are what PowerPoint and LibreOffice draw, so they always hold the points the workbook holds.
import { attributesOf, childElements, elementRange, localName, tagName, textContent } from "../xml/access.ts";
import { escapeAttribute, escapeText } from "../xml/escape.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { descendants, kid, kids } from "../sml/xml.ts";
import { cellLabels } from "./cell-labels.ts";
import { boundPrefix, type Palette } from "./colours.ts";
import { placesOf } from "./combine.ts";
import { labelFormatSplices } from "./format.ts";
import type { ChartRead } from "./model.ts";
import { allStay, inPlaces, moved, placeIn, rewritten, type AtPlace, type PointsFrom } from "./points.ts";
import { A, CHART, onFirst, valOf } from "./read.ts";
import type { Ground } from "./shades.ts";
import { namesAxisSplices } from "./time-axis.ts";
import {
  colourPlan,
  hiddenSeries,
  newLook,
  newPointLooks,
  perPoint,
  recoloured,
  type NewLook,
  type Prefixes,
  type SeriesColours,
} from "./series-look.ts";
import { asKept, inNewOrder } from "./series-order.ts";

export interface SeriesOut {
  /** The series it rewrites, from 0 in ChartRead.series; null for a new one. */
  readonly from: number | null;
  /** null: a kept series says of its name what it said, or none, but for the cell it names. */
  readonly name: string | null;
  readonly nameRef: string | null;
  readonly values: readonly (number | null)[];
  /** A kept series' points stay as the part has them, with what no number says of one; `values` counts them. */
  readonly stays?: true;
  readonly valuesRef: string | null;
  /** A scatter's x values, where the series has its own and they are others now. */
  readonly x?: { readonly ref: string | null; readonly points: readonly (number | null)[] } | undefined;
  /** The format its own values are drawn in; absent: the one it has, a new one the chart's. */
  readonly format?: string | undefined;
  /** Which of the points it had, a new one its template, each is now, where they stand otherwise: what is drawn at one alone goes with it. */
  readonly points?: PointsFrom | undefined;
  /** The cells the labels it takes from cells are then in, null for cells of no workbook here; absent: those labels stay as they are. */
  readonly labelCells?: string | null | undefined;
}
export interface DataOut {
  /** All numbers, dates among them, or all text; null: what each series says of its categories stays as it is. */
  readonly categories: readonly number[] | readonly string[] | null;
  readonly categoriesRef: string | null;
  /** In the order the chart draws them. */
  readonly series: readonly SeriesOut[];
  /** Which colour each series draws in after the change (series-look.ts). */
  readonly colours: SeriesColours;
  /** The number format its value labels take; undefined: the one they have. */
  readonly labelFormat: string | undefined;
  /** What the cell says then that the chart's title is read from; undefined: what it said. */
  readonly title?: string | undefined;
}

/** What a series' categories and values stand in. */
interface Tags {
  readonly cat: "cat" | "xVal";
  readonly val: "val" | "yVal";
}
const OVER: Tags = { cat: "cat", val: "val" };
const AT_X: Tags = { cat: "xVal", val: "yVal" };

const prefixOfEl = (t: XmlTokens, el: number): string => {
  const name = tagName(t, el);
  return name.slice(0, name.length - localName(name).length);
};

const x = (s: string): string => escapeText(s);

function pts(p: string, values: readonly (string | number | null)[]): string {
  const body = values
    .map((v, i) => (v === null ? "" : `<${p}pt idx="${i}"><${p}v>${x(String(v))}</${p}v></${p}pt>`))
    .join("");
  return `<${p}ptCount val="${values.length}"/>${body}`;
}

function strData(p: string, ref: string | null, values: readonly string[]): string {
  return ref === null
    ? `<${p}strLit>${pts(p, values)}</${p}strLit>`
    : `<${p}strRef><${p}f>${x(ref)}</${p}f><${p}strCache>${pts(p, values)}</${p}strCache></${p}strRef>`;
}

function numData(
  p: string,
  ref: string | null,
  formatCode: string,
  values: readonly (number | null)[],
): string {
  const fc = `<${p}formatCode>${x(formatCode)}</${p}formatCode>`;
  return ref === null
    ? `<${p}numLit>${fc}${pts(p, values)}</${p}numLit>`
    : `<${p}numRef><${p}f>${x(ref)}</${p}f><${p}numCache>${fc}${pts(p, values)}</${p}numCache></${p}numRef>`;
}

const numbered = (cs: NonNullable<DataOut["categories"]>): cs is readonly number[] => typeof cs[0] === "number";

function catData(p: string, read: ChartRead, { categories, categoriesRef }: DataOut, s: SeriesOut, { cat }: Tags): string | null {
  const own = s.x === undefined ? null : numData(p, s.x.ref, read.series[s.from ?? 0]?.categories.formatCode ?? "General", s.x.points);
  if (own === null && categories === null) return null;
  const inner =
    own ??
    (categories === null || !numbered(categories)
      ? strData(p, categoriesRef, categories ?? [])
      : numData(p, categoriesRef, read.series[0]?.categories.formatCode ?? "General", categories));
  return `<${p}${cat}>${inner}</${p}${cat}>`;
}

function parts(p: string, read: ChartRead, out: DataOut, s: SeriesOut, fc: string, tags: Tags) {
  const name = s.name === null ? null : s.nameRef === null ? `<${p}v>${x(s.name)}</${p}v>` : strData(p, s.nameRef, [s.name]);
  return {
    tx: name === null ? null : `<${p}tx>${name}</${p}tx>`,
    cat: catData(p, read, out, s, tags),
    val: s.stays === true ? null : `<${p}${tags.val}>${numData(p, s.valuesRef, fc, s.values)}</${p}${tags.val}>`,
  };
}

/** Where a missing child goes: before the first of these that the series holds. */
const BEFORE: Readonly<Record<string, readonly string[]>> = {
  tx: [
    "spPr",
    "invertIfNegative",
    "pictureOptions",
    "marker",
    "explosion",
    "dPt",
    "dLbls",
    "trendline",
    "errBars",
    "cat",
    "xVal",
    "val",
    "yVal",
    "smooth",
    "shape",
    "extLst",
  ],
  cat: ["val", "yVal", "smooth", "shape", "extLst"],
};

/** The text of an element set, where it is another. */
const worded = (t: XmlTokens, el: number | undefined, text: string | null): XmlSplice[] =>
  el === undefined || text === null || textContent(t, el).trim() === text
    ? []
    : [{ ...elementRange(t, el), text: `<${tagName(t, el)}>${x(text)}</${tagName(t, el)}>` }];

/** An attribute's value set, where the element has it. */
const valued = (t: XmlTokens, el: number | undefined, name: string, text: string): XmlSplice[] =>
  (el === undefined ? [] : attributesOf(t, el))
    .filter((a) => a.name === name)
    .map((a) => ({ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(text, '"') }));

/** The cells a series' name or its values are read from, where they are others now. */
function cellsAt(t: XmlTokens, el: number, local: "tx" | Tags["val"], ref: string | null): XmlSplice[] {
  const of = kid(t, el, local, CHART);
  const from = of === undefined ? undefined : childElements(t, of)[0];
  return from === undefined ? [] : worded(t, kid(t, from, "f", CHART), ref);
}

/** What is written of a series whose points stay: the cells they are read from, their format, and how many there are. */
function stayed(t: XmlTokens, el: number, s: SeriesOut, fc: string, formatted: boolean, tag: Tags["val"]): XmlSplice[] {
  const val = kid(t, el, tag, CHART);
  const holder = val === undefined ? undefined : childElements(t, val)[0];
  const cache = holder === undefined ? undefined : (kid(t, holder, "numCache", CHART) ?? holder);
  const points = cache === undefined ? [] : kids(t, cache, "pt", CHART);
  return [
    ...cellsAt(t, el, tag, s.valuesRef),
    ...(cache === undefined || !formatted ? [] : worded(t, kid(t, cache, "formatCode", CHART), fc)),
    ...(formatted ? points.flatMap((k) => valued(t, k, "formatCode", fc)) : []),
    ...(cache === undefined || s.values.length === 0 ? [] : valued(t, kid(t, cache, "ptCount", CHART), "val", String(s.values.length))),
  ];
}

function rewriteKept(
  t: XmlTokens,
  el: number,
  p: string,
  part: ReturnType<typeof parts>,
  order: number,
  { s, fc, formatted, tags }: { readonly s: SeriesOut; readonly fc: string; readonly formatted: boolean; readonly tags: Tags },
): XmlSplice[] {
  const kids = childElements(t, el);
  const out: XmlSplice[] = [];
  const put = (local: "tx" | "cat" | "val", text: string): void => {
    const tag = local === "tx" ? local : tags[local];
    const had = kids.find((k) => localName(tagName(t, k)) === tag);
    if (had !== undefined) {
      out.push({ ...elementRange(t, had), text });
      return;
    }
    const next = kids.find((k) => (BEFORE[local] ?? []).includes(localName(tagName(t, k))));
    const at = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
    out.push({ from: at, to: at, text });
  };
  if (part.tx === null) out.push(...cellsAt(t, el, "tx", s.nameRef));
  else put("tx", part.tx);
  if (part.cat !== null) put("cat", part.cat);
  if (part.val === null) out.push(...stayed(t, el, s, fc, formatted, tags.val));
  else put("val", part.val);
  const o = kid(t, el, "order", CHART);
  if (o !== undefined) out.push({ ...elementRange(t, o), text: `<${p}order val="${order}"/>` });
  return out;
}

/** The looks of a series' points once these stand as `from` says, with one for each new slice of a pie. */
type Looks = (looks: readonly number[], from: PointsFrom) => readonly AtPlace[];

/** What a series draws at one point alone, gone with its points: its looks, its labels, and those it takes from cells. */
function atPoints(t: XmlTokens, el: number, p: string, { points, labelCells }: SeriesOut, looks: Looks): XmlSplice[] {
  if (points === undefined) return [];
  const own = kids(t, el, "dPt", CHART);
  const all = kid(t, el, "dLbls", CHART);
  const labels = all === undefined ? [] : kids(t, all, "dLbl", CHART);
  const taken = labelCells === undefined ? null : cellLabels(t, el);
  return [
    ...rewritten(t, own, looks(own, points)),
    ...rewritten(t, labels, moved(t, labels, placeIn(points))),
    ...(taken === null
      ? []
      : [
          ...worded(t, taken.f, labelCells ?? null),
          { ...elementRange(t, taken.cache), text: `<${tagName(t, taken.cache)}>${pts(p, points.map((i) => (i === null ? null : (taken.texts[i] ?? null))))}</${tagName(t, taken.cache)}>` },
        ]),
  ];
}

const labelsIn = (t: XmlTokens, holders: readonly number[], code: string | undefined): XmlSplice[] =>
  code === undefined ? [] : labelFormatSplices(t, holders, code);

/** A series' c:dLbls as another takes it: in the format `code` where there is one, with no point's own label. */
function labelsAlike(t: XmlTokens, ser: number, dLbls: number, code: string | undefined): string {
  const r = elementRange(t, dLbls);
  const points = childElements(t, dLbls)
    .filter((k) => ["dLbl", "extLst"].includes(localName(tagName(t, k))))
    .map((k) => elementRange(t, k));
  const format = labelsIn(t, [ser], code).filter(
    (s) => !points.some((p) => s.from > p.from && s.to < p.to),
  );
  return spliceXml(
    t.source.slice(r.from, r.to),
    [...format, ...points.map((p) => ({ ...p, text: "" }))].map((s) => ({
      ...s,
      from: s.from - r.from,
      to: s.to - r.from,
    })),
  );
}

/** An element as the part has it written; "" for none. */
function raw(t: XmlTokens, el: number | undefined): string {
  if (el === undefined) return "";
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
}

const DROPPED = new Set(["dPt", "trendline", "errBars", "extLst"]);
const OWN = new Set(["idx", "order", "tx", "spPr", "cat", "val", "xVal", "yVal"]);

/**
 * A new series cut from the template's text in the schema's order: index, order, name, look, the template's other
 * settings that come before its data (a bar's invertIfNegative, a line's marker), the data, then those after (smooth).
 * Categories that stay as they are it takes from the template, on as many levels as they have.
 * Where every series of the chart writes its values, it does too, with no point's own label among them. A ring of a
 * doughnut draws each point as the others do.
 */
function newSeries(
  t: XmlTokens,
  n: NewLook,
  part: ReturnType<typeof parts>,
  order: number,
  x: Prefixes & {
    readonly labelled: boolean;
    readonly labelFormat: string | undefined;
    /** A colour for each point, and not for the series. */
    readonly points: boolean;
    readonly tags: Tags;
    /** The looks of its template's points as they stand now; null where they stand as they did. */
    readonly looks: ((own: readonly number[]) => readonly AtPlace[]) | null;
  },
): string {
  const { p } = x;
  const tpl = n.tpl;
  const recolour = recoloured(t, n);
  const kids = childElements(t, tpl);
  const val = kids.findIndex((k) => localName(tagName(t, k)) === x.tags.val);
  const keep = (k: number): boolean => {
    const local = localName(tagName(t, k));
    return (!DROPPED.has(local) || (local === "dPt" && x.points)) && !OWN.has(local) && (local !== "dLbls" || x.labelled);
  };
  const text = (k: number): string => {
    if (localName(tagName(t, k)) === "dLbls") return recolour(labelsAlike(t, tpl, k, x.labelFormat));
    return localName(tagName(t, k)) === "dPt" ? raw(t, k) : recolour(raw(t, k));
  };
  const own = kids.filter((k) => localName(tagName(t, k)) === "dPt");
  const looks = x.looks === null || !x.points ? null : inPlaces(x.looks(own));
  const before = kids.filter((k, i) => keep(k) && (val < 0 || i < val)).map((k) => (looks === null || !own.includes(k) ? text(k) : k === own[0] ? looks : ""));
  const after = kids.filter((k, i) => keep(k) && val >= 0 && i > val).map(text);
  return [
    `<${p}ser><${p}idx val="${n.idx}"/><${p}order val="${order}"/>`,
    part.tx ?? "",
    newLook(t, n, x),
    ...before,
    part.cat ?? raw(t, kid(t, tpl, x.tags.cat, CHART)),
    part.val ?? "",
    ...after,
    `</${p}ser>`,
  ].join("");
}

/** The c:order of `n` series, one after another, with none that a series has which a filter hides. */
function freeOrders(t: XmlTokens, n: number): number[] {
  const hidden = new Set(hiddenSeries(t).map((el) => valOf(t, el, "order")));
  const out: number[] = [];
  for (let order = 0; out.length < n; order++) if (!hidden.has(String(order))) out.push(order);
  return out;
}

/** The chart's title as the cell it is read from says it now. */
function titleSaid(t: XmlTokens, { title }: ChartRead, now: string | undefined): XmlSplice[] {
  const v = title === null || now === undefined ? undefined : descendants(t, title.el, "v", CHART)[0];
  return v === undefined ? [] : worded(t, v, now ?? null);
}

/** The legend's entries that somebody took out or gave a look, each by the place of its slice in a pie, else of its series. */
function entriesMoved(t: XmlTokens, read: ChartRead, out: DataOut, slices: boolean): XmlSplice[] {
  const entries = descendants(t, t.root, "legendEntry", CHART);
  const [had, now] = [read.series.length, out.series.length];
  const points = slices ? out.series.find((s) => s.points !== undefined)?.points : undefined;
  const series = out.series.map((s) => s.from);
  if (entries.length === 0 || (slices ? points === undefined : allStay(series, had))) return [];
  // The trend lines stand after all the series.
  const to = slices ? placeIn(points ?? []) : (was: number): number | null => (was < had ? placeIn(series)(was) : was - had + now);
  return rewritten(t, entries, moved(t, entries, to));
}

/**
 * The splices that make the chart draw `out`, or why they cannot: a chart of one plot, or of columns, lines and areas,
 * whose series each stay in their plot, a new one going into its template's. `palette` is the colours
 * its series draw with by c:idx (colours.ts), which a series that comes or goes leaves on the series that had them, and
 * `ground` what those colours are seen on.
 */
export function dataSplices(
  t: XmlTokens,
  read: ChartRead,
  out: DataOut,
  palette: Palette,
  ground: Ground | null,
): XmlSplice[] | string {
  const plot = read.plots[0];
  if (plot === undefined || (read.plots.length > 1 && placesOf(t, read) === null)) return "it combines chart types";
  const a = boundPrefix(t, A);
  const tags = plot.local === "scatterChart" ? AT_X : OVER;
  const x = {
    tags,
    points: perPoint(t, plot.el, out.series.length),
    p: prefixOfEl(t, t.root),
    a: a ?? "a:",
    bound: a !== null,
    labelled: read.series.every((s) => s.showsValues),
    labelFormat: out.labelFormat,
  };
  const fc = read.series[0]?.values.formatCode ?? "General";
  const from = out.series.map((s) => s.from);
  const stays = from.flatMap((i) => (i === null ? [] : (read.series[i]?.el ?? [])));
  const first = onFirst(t, read);
  const splices = labelsIn(t, [...read.plots.map((q) => q.el), ...stays].filter((el) => first.has(el)), out.labelFormat);
  if (read.series[0]?.categories.kind === "number" && out.categories !== null && !numbered(out.categories)) splices.push(...namesAxisSplices(t, read));
  splices.push(...titleSaid(t, read, out.title), ...entriesMoved(t, read, out, x.points));
  const plan = colourPlan(t, read, from, palette, { ...x, by: out.colours }, ground);
  const looks = [...(plan?.fresh ?? [])];
  const pointed: Looks = (own, points) => [...moved(t, own, placeIn(points)), ...(x.points ? newPointLooks(t, own, points, x.a, ground) : [])];
  const orders = freeOrders(t, out.series.length);
  const now: (number | string)[] = [];
  const fresh: { readonly text: string; readonly tpl: number }[] = [];
  out.series.forEach((s, k) => {
    const order = orders[k] ?? k;
    const code = s.format ?? read.series[s.from ?? -1]?.values.formatCode ?? fc;
    const part = parts(x.p, read, out, s, code, tags);
    const el = s.from === null ? undefined : read.series[s.from]?.el;
    const n = el === undefined ? looks.shift() : undefined;
    if (el !== undefined) splices.push(...rewriteKept(t, el, x.p, part, order, { s, fc: code, formatted: out.labelFormat !== undefined, tags }), ...atPoints(t, el, x.p, s, pointed));
    if (el !== undefined) now.push(el);
    if (n === undefined) return;
    // The labels it copies may be fixed in a format its neighbour has of its own.
    const like = read.series.find((r) => r.el === n.tpl)?.values.formatCode ?? fc;
    const { points } = s;
    const text = newSeries(t, n, part, order, {
      ...x,
      labelFormat: s.format ?? out.labelFormat ?? (like === fc ? undefined : fc),
      looks: points === undefined ? null : (own) => pointed(own, points),
    });
    now.push(text);
    fresh.push({ text, tpl: n.tpl });
  });
  splices.push(...(plan?.kept ?? []));
  const was = read.series.map((s) => s.el);
  // Several plots draw their series by c:order, wherever each stands; a new one goes in its template's plot.
  if (read.plots.length === 1 && !asKept(from)) return inNewOrder(t, was, now, splices);
  for (const el of was) if (!now.includes(el)) splices.push({ ...elementRange(t, el), text: "" });
  if (fresh.length === 0) return splices;
  const last = was.at(-1);
  if (last === undefined) return "it has no series to copy a new one's look from";
  for (const { text, tpl } of fresh) {
    const at = elementRange(t, read.plots.length === 1 ? last : tpl).to;
    splices.push({ from: at, to: at, text });
  }
  return splices;
}
