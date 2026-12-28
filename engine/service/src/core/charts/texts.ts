// A chart's words, each by what a person calls its place: the title, each axis title, each series' name, each text
// category and each data label's own text, in that order. Each knows what writes it: the runs of a c:rich, or every
// c:v that caches one cell's text (a category is cached once per series) with the cell itself.
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import { TOKEN, type XmlTokens } from "../xml/tokenize.ts";
import { attr, int, kid, kids } from "../sml/xml.ts";
import type { ChartRead, ChartText } from "./model.ts";
import { A, CHART } from "./read.ts";

/** A cell a text is cached from: the reference and the point's index in it. */
export interface TextCell {
  readonly ref: string;
  readonly index: number;
}
export type TextWrite =
  | { readonly kind: "rich"; readonly tx: number }
  | { readonly kind: "values"; readonly vs: readonly number[]; readonly cell: TextCell | null };

export interface ChartTextItem {
  /** "title", "value axis title", "second value axis title", "series 2 name", "category 3", "series 1 label 4": no two alike. */
  readonly place: string;
  readonly text: string;
  readonly write: TextWrite;
}

/** The c:v of point `idx` in a c:strRef's cache, a c:numRef's, or a literal. */
export function pointV(t: XmlTokens, holder: number, idx: number): number | undefined {
  const local = localName(tagName(t, holder));
  const cache =
    local === "strRef"
      ? kid(t, holder, "strCache", CHART)
      : local === "numRef"
        ? kid(t, holder, "numCache", CHART)
        : holder;
  if (cache === undefined) return undefined;
  const pt = kids(t, cache, "pt", CHART).find((p) => int(attr(t, p, "idx")) === idx);
  return pt === undefined ? undefined : kid(t, pt, "v", CHART);
}

/** What writes a c:tx's text. */
function writeOf(t: XmlTokens, x: ChartText): TextWrite | null {
  if (x.from === "rich") return { kind: "rich", tx: x.el };
  if (x.from === "typed") {
    const v = kid(t, x.el, "v", CHART);
    return v === undefined ? null : { kind: "values", vs: [v], cell: null };
  }
  const ref = kid(t, x.el, "strRef", CHART);
  const v = ref === undefined ? undefined : pointV(t, ref, 0);
  if (v === undefined) return null;
  return { kind: "values", vs: [v], cell: x.ref === null ? null : { ref: x.ref, index: 0 } };
}

const AXIS = { category: "category", value: "value", date: "date", series: "series" } as const;

function categoryItems(t: XmlTokens, read: ChartRead): ChartTextItem[] {
  const first = read.series[0]?.categories;
  if (first === undefined || first.kind !== "text" || first.el === null) return [];
  // Every series that reads the same categories caches them again; all of those copies move together.
  const holders = read.series.flatMap((s) => {
    const c = s.categories;
    if (c.el === null || c.kind !== "text" || c.ref !== first.ref) return [];
    const h = childElements(t, c.el)[0];
    return h === undefined ? [] : [h];
  });
  return first.points.flatMap((p, i) => {
    if (typeof p !== "string") return [];
    const vs = holders.flatMap((h) => pointV(t, h, i) ?? []);
    const cell = first.ref === null || first.literal ? null : { ref: first.ref, index: i };
    return [{ place: `category ${i + 1}`, text: p, write: { kind: "values" as const, vs, cell } }];
  });
}

const ITEMS = new WeakMap<ChartRead, readonly ChartTextItem[]>();

/** The chart's words in the view's order, looked for once in what was read of it. */
export function chartTextItems(t: XmlTokens, read: ChartRead): readonly ChartTextItem[] {
  const items = ITEMS.get(read) ?? itemsAnew(t, read);
  ITEMS.set(read, items);
  return items;
}

function itemsAnew(t: XmlTokens, read: ChartRead): ChartTextItem[] {
  const out: ChartTextItem[] = [];
  const put = (place: string, x: ChartText | null): void => {
    const write = x === null ? null : writeOf(t, x);
    if (x !== null && write !== null) out.push({ place, text: x.text, write });
  };
  if (!read.titleDeleted) put("title", read.title);
  const axes = read.axes.filter((a) => !a.deleted);
  axes.forEach((a, i) => put(`${axes.findIndex((b) => b.kind === a.kind) < i ? "second " : ""}${AXIS[a.kind]} axis title`, a.title));
  read.series.forEach((s, i) => put(`series ${i + 1} name`, s.name));
  for (const x of categoryItems(t, read)) out.push(x);
  read.series.forEach((s, i) => {
    for (const l of s.labels) put(`series ${i + 1} label ${l.point + 1}`, l.text);
  });
  return out;
}

/** The splice that makes an element's text `text`, an empty element written out whole. */
export function innerText(t: XmlTokens, el: number, text: string): XmlSplice {
  const name = tagName(t, el);
  if (t.kind[el] === TOKEN.empty) {
    const from = t.start[el] ?? 0;
    const to = t.start[el + 1] ?? from;
    const head = t.source.slice(from, to).replace(/\s*\/>$/u, ">");
    return { from, to, text: `${head}${escapeText(text)}</${name}>` };
  }
  const end = t.pair[el] ?? el;
  return { from: t.start[el + 1] ?? 0, to: t.start[end] ?? 0, text: escapeText(text) };
}

interface Seg {
  readonly from: number;
  readonly to: number;
  /** The a:t that holds it; null for a break or the space between paragraphs. */
  readonly el: number | null;
  readonly text: string;
}

function richSegments(t: XmlTokens, tx: number): Seg[] {
  const rich = kid(t, tx, "rich", CHART);
  if (rich === undefined) return [];
  const out: Seg[] = [];
  let at = 0;
  const push = (el: number | null, text: string): void => {
    out.push({ from: at, to: at + text.length, el, text });
    at += text.length;
  };
  kids(t, rich, "p", A).forEach((p, k) => {
    if (k > 0) push(null, " ");
    for (const r of childElements(t, p)) {
      const name = localName(tagName(t, r));
      if (name === "br") push(null, "\n");
      if (name !== "r" && name !== "fld") continue;
      const x = kid(t, r, "t", A);
      if (x !== undefined) push(x, textContent(t, x));
    }
  });
  return out;
}

/**
 * The splices that put `replace` over [from, to) of a rich text: the words land in the first run the span starts in,
 * and the rest of the span leaves the runs it covered, so words outside it keep their runs. A span over a line break
 * or between two paragraphs is refused with why.
 */
function richSplices(
  t: XmlTokens,
  tx: number,
  span: { readonly from: number; readonly to: number },
  replace: string,
): XmlSplice[] | string {
  const segs = richSegments(t, tx);
  const hit = segs.filter((s) =>
    span.from === span.to
      ? s.from <= span.from && span.from <= s.to
      : s.from < span.to && span.from < s.to,
  );
  if (hit.some((s) => s.el === null)) return "the words run over a line break of the chart's text";
  const first = hit[0];
  if (first === undefined) return "the words are not in the chart's text";
  return hit.map((s) => {
    const keepHead = s === first ? s.text.slice(0, Math.max(0, span.from - s.from)) : "";
    const keepTail = s.text.slice(Math.max(0, span.to - s.from));
    const words = s === first ? replace : "";
    return innerText(t, s.el ?? 0, `${keepHead}${words}${span.to <= s.to ? keepTail : ""}`);
  });
}

/** The splices that write an item's text with [from, to) replaced, or why they cannot. */
export function itemSplices(
  t: XmlTokens,
  item: ChartTextItem,
  span: { readonly from: number; readonly to: number },
  replace: string,
): XmlSplice[] | string {
  if (item.write.kind === "rich") return richSplices(t, item.write.tx, span, replace);
  const after = `${item.text.slice(0, span.from)}${replace}${item.text.slice(span.to)}`;
  return item.write.vs.map((v) => innerText(t, v, after));
}
