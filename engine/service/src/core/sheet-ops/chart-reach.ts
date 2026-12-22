// The cells a sheet's charts, and the text boxes of its drawing, reach over as they are drawn: a frame anchored to two
// cells ends in the second, one anchored to a single cell, as openpyxl writes it, or to the page has a size of its own
// that the columns and rows under it tell in cells (ECMA-376 Part 1, 20.5).
import type { OpenDocument } from "@agentic-office/contracts";
import type { Area } from "@agentic-office/types";
import { A, CHART, EMU_PT } from "../charts/index.ts";
import { partXml } from "../opc/index.ts";
import { columnPoints } from "../printing/measure.ts";
import type { ChartModel, SheetModel } from "../sml/index.ts";
import { XDR } from "../sml/strict.ts";
import { attr, descendants, int, isEl, kid, relId } from "../sml/xml.ts";
import { childElements, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

/** A row's height in points where neither it nor its sheet states one. */
const ROW_PT = 15;
/** The share of a column or row a frame reaches into from which on it stands over it: less is an edge. */
const INTO = 0.3;
const LAST = { row: 1_048_576, col: 16_384 };

/** Where a frame starts and ends along one axis, in points from the sheet's first cell. */
export interface Span {
  readonly from: number;
  readonly to: number;
}

/** A chart, a text box or another piece as it is drawn, in the drawing's order: a later one is drawn over an earlier. */
export interface Drawn {
  readonly chart: ChartModel | null;
  /** A shape's words, "" for a piece with none. */
  readonly words: string;
  /** The cells it stands over. */
  readonly over: Area;
  readonly x: Span;
  readonly y: Span;
}

type Axis = "row" | "col";
/** A sheet's columns or rows as lengths in points. */
interface Ruler {
  /** Where the column or row `i`, from 1, begins. */
  readonly start: (i: number) => number;
  /** The first and last a span stands over. */
  readonly over: (s: Span) => readonly [number, number];
}

function rulerOf(s: SheetModel, axis: Axis): Ruler {
  const size = (i: number): number => {
    if (axis === "col") return columnPoints(s, i);
    const row = s.rows.get(i);
    return row?.hidden === true ? 0 : (row?.size ?? s.defaultHeight ?? ROW_PT);
  };
  const starts = [0, 0];
  const start = (i: number): number => {
    for (let k = starts.length; k <= i; k++) starts.push((starts[k - 1] ?? 0) + size(k - 1));
    return starts[i] ?? 0;
  };
  /** The one a point lies in. */
  const at = (pt: number): number => {
    let i = 1;
    while (i < LAST[axis] && start(i + 1) <= pt) i++;
    return i;
  };
  return {
    start,
    over: ({ from, to }) => {
      const [first, last] = [at(from), at(Math.max(from, to - 0.01))];
      const a = first < last && start(first + 1) - from < size(first) * INTO ? first + 1 : first;
      return [a, last > a && to - start(last) < size(last) * INTO ? last - 1 : last];
    },
  };
}

/** Where an anchor's frame starts and ends along one axis; null for one that says none. */
function spanOf(t: XmlTokens, anchor: number, ruler: Ruler, axis: Axis): Span | null {
  const corner = (end: "from" | "to"): number | null => {
    const el = kid(t, anchor, end, XDR);
    const read = (name: string): number | null => {
      const k = el === undefined ? undefined : kid(t, el, name, XDR);
      return k === undefined ? null : int(textContent(t, k));
    };
    const at = read(axis);
    return at === null ? null : ruler.start(at + 1) + (read(`${axis}Off`) ?? 0) / EMU_PT;
  };
  const length = (name: "pos" | "ext", of: string): number | null => {
    const el = kid(t, anchor, name, XDR);
    const n = el === undefined ? null : int(attr(t, el, of));
    return n === null ? null : n / EMU_PT;
  };
  const from = corner("from") ?? length("pos", axis === "col" ? "x" : "y");
  const long = length("ext", axis === "col" ? "cx" : "cy");
  const to = corner("to") ?? (from === null || long === null ? null : from + long);
  return from === null || to === null || to <= from ? null : { from, to };
}

function wordsIn(t: XmlTokens, anchor: number): string {
  const body = descendants(t, anchor, "txBody", XDR)[0];
  return body === undefined ? "" : descendants(t, body, "t", A).map((x) => textContent(t, x)).join(" ").replace(/\s+/gu, " ").trim();
}

/** The charts of `sheet` and the other pieces of its drawing, in the order they are drawn. */
export function drawnOver(doc: OpenDocument, sheet: SheetModel): readonly Drawn[] {
  const part = sheet.charts[0]?.drawing;
  const read = part === undefined ? undefined : partXml(doc, part);
  if (read?.ok !== true) return [];
  const t = read.xml.tokens;
  const [cols, rows] = [rulerOf(sheet, "col"), rulerOf(sheet, "row")];
  return childElements(t, t.root).flatMap((el): Drawn[] => {
    if (!["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"].some((name) => isEl(t, el, name, XDR))) return [];
    const [x, y] = [spanOf(t, el, cols, "col"), spanOf(t, el, rows, "row")];
    const ref = descendants(t, el, "chart", CHART)[0];
    const chart = ref === undefined ? null : (sheet.charts.find((c) => c.rid === relId(t, ref)) ?? null);
    const words = ref === undefined ? wordsIn(t, el) : "";
    if (x === null || y === null) return [];
    const [[left, right], [top, bottom]] = [cols.over(x), rows.over(y)];
    return [{ chart, words, over: { top, bottom, left, right }, x, y }];
  });
}
