// Column widths, row heights and frozen panes in a worksheet part (ECMA-376 Part 1). <cols> is written again from
// its <col> entries with the new widths: each entry keeps its other attributes, and adjacent columns whose
// attributes are equal share one entry. The first <sheetView>'s <pane> is replaced, and a selection of a pane the
// view no longer has goes with the old one. Every other character of the part is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import {
  attrAt,
  childNamed,
  childrenNamed,
  removal,
  tokensOf,
} from "../refs/sheet-xml.ts";
import type { SheetModel } from "../sml/index.ts";
import {
  attributesOf,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { rowTagSplices, type RowAttrs } from "./row-tags.ts";
import { cellPrefix } from "./rows.ts";

export interface Frozen {
  readonly rows: number;
  readonly cols: number;
}

type Attrs = ReadonlyMap<string, string>;

/** Each column's attributes but min and max, from the part's <col> entries. */
function columnsOf(t: XmlTokens, list: number | undefined): Map<number, Attrs> {
  const out = new Map<number, Attrs>();
  if (list === undefined) return out;
  for (const el of childrenNamed(t, list, "col")) {
    const min = Number(attrAt(t, el, "min")?.value ?? Number.NaN);
    const max = Number(attrAt(t, el, "max")?.value ?? Number.NaN);
    if (!Number.isInteger(min) || !Number.isInteger(max)) continue;
    const attrs = new Map(
      attributesOf(t, el)
        .filter((a) => a.name !== "min" && a.name !== "max")
        .map((a) => [a.name, decodeAttribute(a.raw)] as const),
    );
    for (let c = Math.max(1, min); c <= max; c++) out.set(c, attrs);
  }
  return out;
}

const widthText = (w: number): string => String(Math.round(w * 1e6) / 1e6);

function colsText(cols: ReadonlyMap<number, Attrs>, p: string): string {
  const order = [...cols.keys()].sort((a, b) => a - b);
  const key = (a: Attrs | undefined): string => JSON.stringify([...(a ?? [])]);
  const out: string[] = [];
  for (let i = 0; i < order.length;) {
    const min = order[i] ?? 1;
    const attrs = cols.get(min);
    let max = min;
    while (order[i + 1] === max + 1 && key(cols.get(max + 1)) === key(attrs)) {
      max++;
      i++;
    }
    i++;
    const rest = [...(attrs ?? [])].map(([k, v]) => ` ${k}="${escapeAttribute(v, '"')}"`).join("");
    out.push(`<${p}col min="${min}" max="${max}"${rest}/>`);
  }
  return `<${p}cols>${out.join("")}</${p}cols>`;
}

/** <cols> written again with each column's attributes as `set` leaves them, from those the part gives it. */
export function colsSplice(
  t: XmlTokens,
  set: ReadonlyMap<number, (attrs: Map<string, string>) => void>,
  p: string,
): XmlSplice {
  const list = childNamed(t, t.root, "cols");
  const cols = columnsOf(t, list);
  for (const [col, f] of set) {
    const attrs = new Map(cols.get(col) ?? []);
    f(attrs);
    cols.set(col, attrs);
  }
  if (list !== undefined) {
    const r = elementRange(t, list);
    return { from: r.from, to: r.to, text: colsText(cols, p) };
  }
  const data = childNamed(t, t.root, "sheetData");
  const at =
    data === undefined ? (t.start[t.pair[t.root] ?? t.root] ?? 0) : elementRange(t, data).from;
  return { from: at, to: at, text: colsText(cols, p) };
}

/** Each column's new width, set by hand. */
const widthSets = (
  widths: ReadonlyMap<number, number>,
): Map<number, (attrs: Map<string, string>) => void> =>
  new Map(
    [...widths].map(([col, w]) => [
      col,
      (attrs: Map<string, string>) => {
        attrs.set("width", widthText(w));
        attrs.set("customWidth", "1");
      },
    ]),
  );

/** The panes a frozen view has besides topLeft, and the one that takes the cursor. */
function panesOf(f: Frozen): { readonly kept: readonly string[]; readonly active: string } {
  if (f.rows > 0 && f.cols > 0)
    return { kept: ["topLeft", "topRight", "bottomLeft", "bottomRight"], active: "bottomRight" };
  return f.rows > 0
    ? { kept: ["topLeft", "bottomLeft"], active: "bottomLeft" }
    : { kept: ["topLeft", "topRight"], active: "topRight" };
}

function paneText(f: Frozen, p: string): string {
  if (f.rows === 0 && f.cols === 0) return "";
  const x = f.cols > 0 ? ` xSplit="${f.cols}"` : "";
  const y = f.rows > 0 ? ` ySplit="${f.rows}"` : "";
  const corner = `${columnLetters(f.cols + 1)}${f.rows + 1}`;
  return `<${p}pane${x}${y} topLeftCell="${corner}" activePane="${panesOf(f).active}" state="frozen"/>`;
}

function viewSplices(t: XmlTokens, view: number, f: Frozen, p: string): XmlSplice[] {
  const pane = paneText(f, p);
  const kept = f.rows === 0 && f.cols === 0 ? ["topLeft"] : panesOf(f).kept;
  if (t.kind[view] === TOKEN.empty) {
    const r = elementRange(t, view);
    const open = t.source.slice(r.from, r.to).replace(/\s*\/>$/u, ">");
    return pane === "" ? [] : [{ ...r, text: `${open}${pane}</${tagName(t, view)}>` }];
  }
  const out: XmlSplice[] = [];
  const old = childNamed(t, view, "pane");
  if (old !== undefined) out.push({ ...elementRange(t, old), text: pane });
  else if (pane !== "") {
    const at = t.start[view + 1] ?? 0;
    out.push({ from: at, to: at, text: pane });
  }
  for (const s of childrenNamed(t, view, "selection")) {
    const name = attrAt(t, s, "pane")?.value;
    if (name !== undefined && !kept.includes(name)) out.push(removal(t, s));
  }
  return out;
}

function paneSplices(t: XmlTokens, f: Frozen, p: string): XmlSplice[] {
  const views = childNamed(t, t.root, "sheetViews");
  const view = views === undefined ? undefined : childNamed(t, views, "sheetView");
  if (view !== undefined) return viewSplices(t, view, f, p);
  const pane = paneText(f, p);
  if (pane === "") return [];
  const text = `<${p}sheetViews><${p}sheetView workbookViewId="0">${pane}</${p}sheetView></${p}sheetViews>`;
  if (views !== undefined) return [{ ...elementRange(t, views), text }];
  const next = ["sheetFormatPr", "cols", "sheetData"]
    .map((n) => childNamed(t, t.root, n))
    .find((el) => el !== undefined);
  const at = next === undefined ? (t.start[t.root + 1] ?? 0) : elementRange(t, next).from;
  return [{ from: at, to: at, text }];
}

/** A row's new height; custom: stored as set by hand, which Excel keeps; by "fit": as Excel fits it, by hand no more. */
export interface RowHeight {
  readonly to: number;
  readonly custom: boolean;
  readonly by?: "set" | "fit";
}
export interface LineHidden {
  readonly axis: "rows" | "cols";
  readonly line: number;
  readonly hidden: boolean;
}

/**
 * Each row's tag as its new height and its hiding leave it. A height Excel may fit itself is written as Excel writes one
 * it fitted, with no customHeight, so Excel and LibreOffice fit the row again; a height asked for and a merged block's
 * row take customHeight, as their fit leaves merged cells out.
 */
function rowTags(heights: ReadonlyMap<number, RowHeight>, hidden: readonly LineHidden[]): Map<number, RowAttrs> {
  const out = new Map<number, RowAttrs>();
  for (const [row, h] of heights)
    out.set(row, {
      ht: String(h.to),
      ...(h.custom ? { customHeight: "1" } : h.by === "fit" ? { customHeight: null } : {}),
    });
  for (const h of hidden)
    if (h.axis === "rows") out.set(h.line, { ...out.get(h.line), hidden: h.hidden ? "1" : null });
  return out;
}

/** Each column's new width, and whether it is hidden: one hidden with no width of its own keeps the sheet's. */
function columnSets(
  sheet: SheetModel,
  widths: ReadonlyMap<number, number>,
  hidden: readonly LineHidden[],
): Map<number, (attrs: Map<string, string>) => void> {
  const out = widthSets(widths);
  for (const h of hidden) {
    if (h.axis !== "cols") continue;
    const width = out.get(h.line);
    out.set(h.line, (attrs) => {
      width?.(attrs);
      if (h.hidden) attrs.set("hidden", "1");
      else attrs.delete("hidden");
      if (!(Number(attrs.get("width") ?? 0) > 0)) attrs.set("width", String(sheet.defaultWidth));
    });
  }
  return out;
}

/** The sheet's part with its columns' new widths, its rows' new heights, its lines hidden or shown and, when given,
 * its panes frozen. */
export function layoutEdit(
  doc: OpenDocument,
  sheet: SheetModel,
  widths: ReadonlyMap<number, number>,
  frozen: Frozen | undefined,
  heights: ReadonlyMap<number, RowHeight> = new Map(),
  hidden: readonly LineHidden[] = [],
): PartEdit {
  if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part to write`);
  const t = tokensOf(doc, sheet.part);
  const p = cellPrefix(t);
  const cols = columnSets(sheet, widths, hidden);
  const splices = [
    ...(frozen === undefined ? [] : paneSplices(t, frozen, p)),
    ...(cols.size === 0 ? [] : [colsSplice(t, cols, p)]),
    ...rowTagSplices(t, rowTags(heights, hidden), p),
  ];
  return { part: sheet.part, text: spliceXml(t.source, splices) };
}
