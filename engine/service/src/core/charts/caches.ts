// A chart's caches brought back to its cells: each series name, category and value cache whose points differ from
// the cells its reference names is written again from them, so a viewer that draws from the cache, and does not
// calculate, shows what the cells hold. A formula cell with no value here keeps its old point: Excel computes it
// when the file opens. Typed points and multi-level categories are left as they are. Excel draws the categories
// from the cells and prints them in the axis's format, General when the axis states none, so a date would print as
// its serial number: such an axis is linked to its cells' format.
import { generalText, renderNumber, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { CHART } from "../sml/strict.ts";
import { attr, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName, textContent } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cellPoint, refCells } from "./data.ts";
import { axisFormatSplice } from "./format.ts";
import type { ChartPoints, ChartRead } from "./model.ts";

type Point = string | number | null;

/**
 * The point a cache holds for `cell`: a number in a number cache; in a text cache the text the cell shows, so a date
 * reads as its date, not its serial number; `was` for an uncomputed formula.
 */
function pointOf(
  book: WorkbookModel,
  cell: CellModel | undefined,
  kind: "text" | "number",
  was: Point,
): Point {
  const v = cellPoint(cell);
  if (v === null && cell?.input.kind === "formula") return was;
  if (kind === "number") return typeof v === "number" ? v : null;
  if (typeof v !== "number" || cell === undefined) return v;
  const r = renderNumber(
    { kind: "number", n: v },
    book.styles.xf(cell.xf)?.code ?? "General",
    book.date1904,
  );
  return "shown" in r ? r.shown : generalText(v);
}

/** The cells' points for a reference, or null when the cache already holds them or names no cells. */
function freshPoints(
  book: WorkbookModel,
  ref: string | null,
  kind: "text" | "number",
  old: { readonly count: number; readonly points: readonly Point[] },
): Point[] | null {
  const r = ref === null ? null : refCells(book, ref);
  if (r === null) return null;
  const now = r.cells.map((c, i) =>
    pointOf(book, r.sheet.cells.get(c.row, c.col), kind, old.points[i] ?? null),
  );
  const same =
    now.length === old.count && now.every((v, i) => String(v) === String(old.points[i] ?? null));
  return same ? null : now;
}

function cacheText(p: string, local: string, formatCode: string | null, points: Point[]): string {
  const fc =
    formatCode === null ? "" : `<${p}formatCode>${escapeText(formatCode)}</${p}formatCode>`;
  const pts = points
    .map((v, i) =>
      v === null ? "" : `<${p}pt idx="${i}"><${p}v>${escapeText(String(v))}</${p}v></${p}pt>`,
    )
    .join("");
  return `<${p}${local}>${fc}<${p}ptCount val="${points.length}"/>${pts}</${p}${local}>`;
}

/** The splice that writes `holder`'s cache (a c:strRef or c:numRef) from `points`. */
function cacheSplice(
  t: XmlTokens,
  holder: number,
  kind: "text" | "number",
  points: Point[],
): XmlSplice | null {
  const name = tagName(t, holder);
  const p = name.slice(0, name.length - localName(name).length);
  const local = kind === "number" ? "numCache" : "strCache";
  const cache = kid(t, holder, local, CHART);
  const fcEl = cache === undefined ? undefined : kid(t, cache, "formatCode", CHART);
  const fc = kind === "number" ? (fcEl === undefined ? "General" : textContent(t, fcEl)) : null;
  const text = cacheText(p, local, fc, points);
  if (cache !== undefined) return { ...elementRange(t, cache), text };
  const f = kid(t, holder, "f", CHART);
  if (f === undefined) return null;
  const at = elementRange(t, f).to;
  return { from: at, to: at, text };
}

function pointsSplice(t: XmlTokens, book: WorkbookModel, d: ChartPoints): XmlSplice | null {
  if (d.el === null || d.literal || (d.kind !== "text" && d.kind !== "number")) return null;
  const holder = childElements(t, d.el)[0];
  const fresh = freshPoints(book, d.ref, d.kind, d);
  return holder === undefined || fresh === null ? null : cacheSplice(t, holder, d.kind, fresh);
}

/** The number format of the first number among the cells `ref` names, when it is not General; else null. */
function numberCode(book: WorkbookModel, ref: string | null): string | null {
  const r = ref === null ? null : refCells(book, ref);
  for (const c of r?.cells ?? []) {
    const cell = r?.sheet.cells.get(c.row, c.col);
    if (typeof cellPoint(cell) !== "number" || cell === undefined) continue;
    const code = book.styles.xf(cell.xf)?.code ?? "General";
    return code === "General" ? null : code;
  }
  return null;
}

/** Each category axis that states no number format, linked to the format of the cells its series' categories read. */
function axisSplices(t: XmlTokens, read: ChartRead, book: WorkbookModel): XmlSplice[] {
  const idOf = (el: number | undefined): string | undefined =>
    el === undefined ? undefined : attr(t, el, "val");
  return read.axes.flatMap((axis) => {
    if (axis.format !== null || (axis.kind !== "category" && axis.kind !== "date")) return [];
    const id = idOf(kid(t, axis.el, "axId", CHART));
    const on = read.series.filter((s) => {
      const plot = read.plots[s.plot]?.el;
      if (plot === undefined || id === undefined) return false;
      return kids(t, plot, "axId", CHART).some((a) => idOf(a) === id);
    });
    const code = on.map((s) => numberCode(book, s.categories.ref)).find((c) => c !== null);
    return code === undefined ? [] : [axisFormatSplice(t, axis.el, null, code)];
  });
}

/**
 * The splices that bring every cache of the chart back to its cells, and its category axes to their cells' format;
 * none when the caches all hold them, so a chart the save does not write again stays as it was.
 */
export function cacheSplices(t: XmlTokens, read: ChartRead, book: WorkbookModel): XmlSplice[] {
  if (read.ex) return [];
  const out: XmlSplice[] = [];
  for (const s of read.series) {
    const name = s.name;
    if (name?.from === "cell" && name.ref !== null) {
      const holder = kid(t, name.el, "strRef", CHART);
      const fresh = freshPoints(book, name.ref, "text", { count: 1, points: [name.text] });
      const splice =
        holder === undefined || fresh === null
          ? null
          : cacheSplice(t, holder, "text", fresh.slice(0, 1));
      if (splice !== null) out.push(splice);
    }
    for (const d of [s.categories, s.values]) {
      const splice = pointsSplice(t, book, d);
      if (splice !== null) out.push(splice);
    }
  }
  return out.length === 0 ? out : [...out, ...axisSplices(t, read, book)];
}
