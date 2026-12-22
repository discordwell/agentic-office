// A chart's text sizes, read, and any property of its texts written, as PowerPoint sets them in the chart's own part: a text's own size in its
// c:txPr, or in a rich text's runs and paragraphs, else the chart's c:txPr, else the default. One written goes
// on each element of the part: a title's runs and paragraphs, an axis's, the legend's or the data labels' c:txPr (a
// new one where it has none), and a legend entry's or a data label's own text.
import type { ChartTextPart } from "@agentic-office/types";
import { FILLS, newEl, PPR_KIDS, readEl, RPR_ATTRS, RPR_KIDS, withAttr, withKid, writeEl, type El } from "../deck-write/el.ts";
import { attr, bool, int, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { drawingMl } from "./colours.ts";
import type { ChartRead } from "./model.ts";
import { A, CHART } from "./read.ts";

export interface ChartTextSize {
  readonly part: ChartTextPart;
  /** Hundredths of a point, as the chart draws it. */
  readonly sz: number;
  /** Whether it is the text's own, or the one the chart states for all its texts; null where neither states one. */
  readonly from: "own" | "chart" | null;
  /** The elements whose text takes the part's size: c:title, an axis, c:dLbls, c:legend. */
  readonly els: readonly number[];
}

/**
 * The size of a text with none of its own: 10 pt, a chart title 18 pt; with a size on the chart's c:txPr, that size,
 * a chart title 1.2 times it. Inference: LibreOffice's chart import draws its automatic texts so.
 */
const DEFAULT_SZ = 1000;
const TITLE_SZ = 1800;
const TITLE_SCALE = 1.2;

/** What follows c:txPr in a data label's group of elements. */
const LABEL_TAIL = ["dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName"]
  .concat(["showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines"])
  .concat(["extLst"]);
/** The schema's order of the children around c:txPr, by the element that holds it. */
const ORDER: Readonly<Record<string, readonly string[]>> = {
  title: ["tx", "layout", "overlay", "spPr", "txPr", "extLst"],
  legend: ["legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"],
  legendEntry: ["idx", "delete", "txPr", "extLst"],
  dLbls: ["dLbl", "delete", "numFmt", "spPr", "txPr", ...LABEL_TAIL],
  dLbl: ["idx", "delete", "layout", "tx", "numFmt", "spPr", "txPr", ...LABEL_TAIL],
  axis: ["axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title"]
    .concat(["numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"])
    .concat(["extLst"]),
};

/** The first size a text body's paragraphs give their text: a run's, else a paragraph's default. */
function bodySz(t: XmlTokens, body: number, runs: boolean): number | null {
  for (const p of kids(t, body, "p", A)) {
    if (runs)
      for (const r of kids(t, p, "r", A)) {
        const pr = kid(t, r, "rPr", A);
        const sz = pr === undefined ? null : int(attr(t, pr, "sz"));
        if (sz !== null) return sz;
      }
    const ppr = kid(t, p, "pPr", A);
    const def = ppr === undefined ? undefined : kid(t, ppr, "defRPr", A);
    const sz = def === undefined ? null : int(attr(t, def, "sz"));
    if (sz !== null) return sz;
  }
  return null;
}

const richOf = (t: XmlTokens, el: number): number | undefined => {
  const tx = kid(t, el, "tx", CHART);
  return tx === undefined ? undefined : kid(t, tx, "rich", CHART);
};

/** An element's own size: its rich text's, else its c:txPr's; null when it has none. */
function ownSz(t: XmlTokens, el: number): number | null {
  const rich = richOf(t, el);
  const fromRich = rich === undefined ? null : bodySz(t, rich, true);
  const pr = kid(t, el, "txPr", CHART);
  return fromRich ?? (pr === undefined ? null : bodySz(t, pr, false));
}

const on = (t: XmlTokens, el: number, name: string): boolean => {
  const k = kid(t, el, name, CHART);
  return k !== undefined && bool(attr(t, k, "val"), true);
};

/** A c:dLbls that draws labels: not deleted, and showing a value, a name or a percent, or a label's own words. */
function draws(t: XmlTokens, d: number): boolean {
  if (on(t, d, "delete")) return false;
  const shows = ["showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"];
  return (
    shows.some((s) => on(t, d, s)) ||
    kids(t, d, "dLbl", CHART).some((l) => richOf(t, l) !== undefined && !on(t, l, "delete"))
  );
}

/** Whether an axis draws its labels: c:tickLblPos is not "none". */
function labelled(t: XmlTokens, axis: number): boolean {
  const pos = kid(t, axis, "tickLblPos", CHART);
  return pos === undefined || attr(t, pos, "val") !== "none";
}

/** The parts of a chart that draw text, each with the elements it is written on, in the order a reader meets them. */
function partsOf(t: XmlTokens, read: ChartRead): { part: ChartTextPart; els: number[] }[] {
  const chart = kid(t, t.root, "chart", CHART);
  if (chart === undefined) return [];
  const out = new Map<ChartTextPart, number[]>();
  const put = (part: ChartTextPart, el: number): void => {
    out.set(part, [...(out.get(part) ?? []), el]);
  };
  const title = kid(t, chart, "title", CHART);
  if (title !== undefined) put("title", title);
  const live = read.axes.filter((a) => !a.deleted);
  for (const a of live) if (labelled(t, a.el)) put(`${a.kind} axis`, a.el);
  for (const a of live) {
    const at = kid(t, a.el, "title", CHART);
    if (at !== undefined) put(`${a.kind} axis title`, at);
  }
  const plots = read.plots.map((p) => p.el);
  for (const holder of [...plots, ...read.series.map((s) => s.el)]) {
    const d = kid(t, holder, "dLbls", CHART);
    if (d !== undefined && draws(t, d)) put("data labels", d);
  }
  const legend = kid(t, chart, "legend", CHART);
  if (legend !== undefined) put("legend", legend);
  return [...out].map(([part, els]) => ({ part, els }));
}

/** The size a part with none of its own draws at, from the chart's own size or none. */
function inheritedSz(part: ChartTextPart, base: number | null): number {
  if (part !== "title") return base ?? DEFAULT_SZ;
  return base === null ? TITLE_SZ : Math.round(base * TITLE_SCALE);
}

/** Each text of the chart with the size it draws at. */
export function chartTextSizes(t: XmlTokens, read: ChartRead): ChartTextSize[] {
  const space = kid(t, t.root, "txPr", CHART);
  const base = space === undefined ? null : bodySz(t, space, false);
  return partsOf(t, read).map(({ part, els }) => {
    const own = els.map((e) => ownSz(t, e)).find((s) => s !== null) ?? null;
    return { part, sz: own ?? inheritedSz(part, base), from: own !== null ? "own" : base !== null ? "chart" : null, els };
  });
}

/** The prefix an element's own name carries, with its colon. */
const pfxOf = (t: XmlTokens, el: number): string => {
  const q = tagName(t, el);
  const c = q.indexOf(":");
  return c < 0 ? "" : q.slice(0, c + 1);
};


/** What a writer sets on a text's run properties, an a:rPr, a:defRPr or a:endParaRPr with DrawingML's prefix `a`. */
export type TextSet = (props: El, a: string) => El;

/** The size, in hundredths of a point. */
export const sizeSet =
  (sz: number): TextSet =>
  (el) =>
    withAttr(el, "sz", String(sz), RPR_ATTRS);

/** The fill of a text in a colour, a theme colour's name or six hex digits. */
export const inkXml = (a: string, colour: string): string =>
  `<${a}solidFill><${a}${/^[0-9A-F]{6}$/u.test(colour) ? "srgbClr" : "schemeClr"} val="${colour}"/></${a}solidFill>`;

/** The colour, as inkXml takes it. */
export const inkSet =
  (colour: string): TextSet =>
  (el, a) =>
    withKid(el, FILLS, A, { local: "solidFill", xml: inkXml(a, colour) }, RPR_KIDS);

const range = (t: XmlTokens, el: number, text: string): XmlSplice => ({
  ...elementRange(t, el),
  text,
});

/** A run's, a field's or a paragraph end's properties as `set` leaves them; a new a:rPr where a run has none. */
function runSplices(t: XmlTokens, p: number, set: TextSet, a: string): XmlSplice[] {
  return childElements(t, p).flatMap((k) => {
    const local = localName(tagName(t, k));
    if (local === "endParaRPr")
      return [range(t, k, writeEl(set(readEl(t, k), a)))];
    if (local !== "r" && local !== "fld") return [];
    const pr = kid(t, k, "rPr", A);
    if (pr !== undefined)
      return [range(t, pr, writeEl(set(readEl(t, pr), a)))];
    const at = t.start[k + 1] ?? 0;
    return t.pair[k] === k ? [] : [{ from: at, to: at, text: writeEl(set(newEl(`${a}rPr`), a)) }];
  });
}

/** Each paragraph of a text body with its default run's properties set, and with `runs` its runs' too. */
function bodySplices(t: XmlTokens, body: number, set: TextSet, runs: boolean): XmlSplice[] {
  return kids(t, body, "p", A).flatMap((p) => {
    const a = pfxOf(t, p);
    const ppr = kid(t, p, "pPr", A);
    const def = ppr === undefined ? undefined : kid(t, ppr, "defRPr", A);
    const defXml = writeEl(set(def === undefined ? newEl(`${a}defRPr`) : readEl(t, def), a));
    const own = runs ? runSplices(t, p, set, a) : [];
    if (ppr !== undefined) {
      const el = withKid(readEl(t, ppr), ["defRPr"], A, { local: "defRPr", xml: defXml }, PPR_KIDS);
      return [range(t, ppr, writeEl(el)), ...own];
    }
    const pPr = `<${a}pPr>${defXml}</${a}pPr>`;
    if (t.pair[p] === p) return [range(t, p, `<${tagName(t, p)}>${pPr}</${tagName(t, p)}>`)];
    const at = t.start[p + 1] ?? 0;
    return [{ from: at, to: at, text: pPr }, ...own];
  });
}

/** A new c:txPr with what `set` states, in the part's prefixes. */
function newTxPr(t: XmlTokens, c: string, set: TextSet): string {
  const { a, ns } = drawingMl(t, c);
  return `<${c}txPr${ns}><${a}bodyPr/><${a}lstStyle/><${a}p><${a}pPr>${writeEl(set(newEl(`${a}defRPr`), a))}</${a}pPr><${a}endParaRPr lang="en-US"/></${a}p></${c}txPr>`;
}

/** The splice that puts `xml` into `el` where `order` puts c:txPr: before the first child after it, else at its end. */
function inserted(t: XmlTokens, el: number, order: readonly string[], xml: string): XmlSplice {
  if (t.pair[el] === el) {
    const r = elementRange(t, el);
    const head = t.source.slice(r.from, r.to).replace(/\s*\/>$/u, ">");
    return range(t, el, `${head}${xml}</${tagName(t, el)}>`);
  }
  const rank = order.indexOf("txPr");
  const next = childElements(t, el).find((k) => order.indexOf(localName(tagName(t, k))) > rank);
  const at = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
  return { from: at, to: at, text: xml };
}

/** An element's text as `set` leaves it: its rich text's, else its c:txPr's, a new one where it has none. */
function elementSplices(
  t: XmlTokens,
  el: number,
  set: TextSet,
  order: readonly string[],
): XmlSplice[] {
  const rich = richOf(t, el);
  if (rich !== undefined) return bodySplices(t, rich, set, true);
  const pr = kid(t, el, "txPr", CHART);
  if (pr !== undefined && kids(t, pr, "p", A).length > 0) return bodySplices(t, pr, set, false);
  const xml = newTxPr(t, pfxOf(t, el), set);
  return pr === undefined ? [inserted(t, el, order, xml)] : [range(t, pr, xml)];
}

/** The splices that set the text an element of a part draws (ChartTextSize.els), its entries' and labels' own with it. */
export function textSplices(t: XmlTokens, el: number, set: TextSet): XmlSplice[] {
  const local = localName(tagName(t, el));
  if (local === "title") return elementSplices(t, el, set, ORDER.title ?? []);
  if (local === "legend")
    return [
      ...elementSplices(t, el, set, ORDER.legend ?? []),
      ...kids(t, el, "legendEntry", CHART)
        .filter((e) => kid(t, e, "txPr", CHART) !== undefined)
        .flatMap((e) => elementSplices(t, e, set, ORDER.legendEntry ?? [])),
    ];
  if (local === "dLbls")
    return [
      ...elementSplices(t, el, set, ORDER.dLbls ?? []),
      ...kids(t, el, "dLbl", CHART)
        .filter((l) => richOf(t, l) !== undefined || kid(t, l, "txPr", CHART) !== undefined)
        .flatMap((l) => elementSplices(t, l, set, ORDER.dLbl ?? [])),
    ];
  return elementSplices(t, el, set, ORDER.axis ?? []);
}
