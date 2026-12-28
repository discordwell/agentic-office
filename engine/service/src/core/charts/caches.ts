// A chart's caches brought back to its cells: each series name, category and value cache whose points differ from
// the cells its reference names is written again from them, so a viewer that draws from the cache, and does not
// calculate, shows what the cells hold. A formula cell with no value here keeps its old point: Excel computes it
// when the file opens. Typed points and multi-level categories are left as they are. Excel draws the categories
// from the cells and prints them in the axis's format, General when the axis states none, so a date would print as
// its serial number: such an axis is linked to its cells' format. A cache, a linked axis and linked labels follow the
// number format their cells took in this batch, whatever they said before: a viewer that reads the cache alone would
// draw 0.5 over cells that show 50%.
import type { SheetKey } from "@agentic-office/types";
import { generalText, renderNumber, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { CHART } from "../sml/strict.ts";
import { attr, bool, kid, kids } from "../sml/xml.ts";
import { childElements, elementRange, localName, tagName, textContent } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cellPoint, cellsRead } from "./data.ts";
import { axisFormatSplice, labelFormatSplice, valueLabels } from "./format.ts";
import type { ChartPoints, ChartRead } from "./model.ts";

type Point = string | number | null;
/** Whether a cell, by its sheet, row and column, took a number format in this batch it had not before. */
export type Formed = (sheet: SheetKey, row: number, col: number) => boolean;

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
  const r = ref === null ? null : cellsRead(book, ref);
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

/** The splice that writes `holder`'s cache (a c:strRef or c:numRef) from `points`, a number's in `code` if given. */
function cacheSplice(
  t: XmlTokens,
  holder: number,
  kind: "text" | "number",
  points: Point[],
  code: string | null = null,
): XmlSplice | null {
  const name = tagName(t, holder);
  const p = name.slice(0, name.length - localName(name).length);
  const local = kind === "number" ? "numCache" : "strCache";
  const cache = kid(t, holder, local, CHART);
  const fcEl = cache === undefined ? undefined : kid(t, cache, "formatCode", CHART);
  const held = fcEl === undefined ? "General" : textContent(t, fcEl);
  const fc = kind === "number" ? (code ?? held) : null;
  const text = cacheText(p, local, fc, points);
  if (cache !== undefined) return { ...elementRange(t, cache), text };
  const f = kid(t, holder, "f", CHART);
  if (f === undefined) return null;
  const at = elementRange(t, f).to;
  return { from: at, to: at, text };
}

/** The number format of the first number among the cells `ref` names, null for General; with `formed`, only where that
 * cell took its format in this batch, General too. */
function numberCode(book: WorkbookModel, ref: string | null, formed: Formed | null): string | null {
  const r = ref === null ? null : cellsRead(book, ref);
  for (const c of r?.cells ?? []) {
    const cell = r?.sheet.cells.get(c.row, c.col);
    if (typeof cellPoint(cell) !== "number" || cell === undefined) continue;
    const code = book.styles.xf(cell.xf)?.code ?? "General";
    const took = formed === null || (r !== null && formed(r.sheet.key, c.row, c.col));
    return !took || (formed === null && code === "General") ? null : code;
  }
  return null;
}

/** The code `d`'s cells took in this batch, where its cache says another; null where they took none. */
function staleCode(book: WorkbookModel, d: ChartPoints, formed: Formed): string | null {
  const code = d.kind === "number" ? numberCode(book, d.ref, formed) : null;
  return code === (d.formatCode ?? "General") ? null : code;
}

/** Labels linked to their cells that state another code than the one the cells of the series `s` took in this batch. */
function labelSplices(t: XmlTokens, book: WorkbookModel, s: ChartRead["series"][number], formed: Formed): XmlSplice[] {
  const code = staleCode(book, s.values, formed);
  if (code === null) return [];
  return valueLabels(t, [s.el]).flatMap((l) => {
    const f = kid(t, l, "numFmt", CHART);
    return f !== undefined && bool(attr(t, f, "sourceLinked"), false) ? [labelFormatSplice(t, l, null, code)] : [];
  });
}

function pointsSplice(t: XmlTokens, book: WorkbookModel, d: ChartPoints, formed: Formed): XmlSplice | null {
  if (d.el === null || d.literal || (d.kind !== "text" && d.kind !== "number")) return null;
  const holder = childElements(t, d.el)[0];
  const fresh = freshPoints(book, d.ref, d.kind, d);
  const code = staleCode(book, d, formed);
  return holder === undefined || (fresh === null && code === null)
    ? null
    : cacheSplice(t, holder, d.kind, fresh ?? [...d.points], code);
}

/**
 * Each category axis that states no number format, linked to the format of the cells its series' categories read; and
 * each axis linked to its cells, with the code they took in this batch for a reader that does not follow the link.
 */
function axisSplices(t: XmlTokens, read: ChartRead, book: WorkbookModel, formed: Formed): XmlSplice[] {
  const idOf = (el: number | undefined): string | undefined =>
    el === undefined ? undefined : attr(t, el, "val");
  return read.axes.flatMap((axis) => {
    const across = axis.kind === "category" || axis.kind === "date";
    const linked = axis.format?.linked === true;
    if (!linked && (axis.format !== null || !across)) return [];
    const id = idOf(kid(t, axis.el, "axId", CHART));
    const on = read.series.filter((s) => {
      const plot = read.plots[s.plot]?.el;
      if (plot === undefined || id === undefined) return false;
      return kids(t, plot, "axId", CHART).some((a) => idOf(a) === id);
    });
    const code = on
      .map((s) => numberCode(book, across ? s.categories.ref : s.values.ref, linked ? formed : null))
      .find((c) => c !== null);
    return code === undefined || code === axis.format?.code ? [] : [axisFormatSplice(t, axis.el, null, code)];
  });
}

/**
 * The splices that bring every cache of the chart back to its cells, and its category axes to their cells' format;
 * none when the caches all hold them, so a chart the save does not write again stays as it was.
 */
export function cacheSplices(t: XmlTokens, read: ChartRead, book: WorkbookModel, formed: Formed): XmlSplice[] {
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
    out.push(...labelSplices(t, book, s, formed));
    for (const d of [s.categories, s.values]) {
      const splice = pointsSplice(t, book, d, formed);
      if (splice !== null) out.push(splice);
    }
  }
  return out.length === 0 ? out : [...out, ...axisSplices(t, read, book, formed)];
}
