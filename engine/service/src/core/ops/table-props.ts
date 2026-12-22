// Cell and grid properties a column edit writes, as markup in the part's own prefix and in the order of CT_TcPr
// (cnfStyle, tcW, gridSpan, hMerge, vMerge, then the rest): a new column's cell, a cell given a new width or span,
// a new table's cell in the place of a cell, and a grid of column widths.
import { shdMarkup } from "../revisions/write/tables.ts";
import { wAt } from "../revisions/write/xml.ts";
import { attr, children, type Named, type WidthUnit } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

const MARKS = new Set(["w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange"]);
const FIRST = ["w:cnfStyle"];
const SIZE = new Set(["w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge"]);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A cell's property children, its revision marks and change left out. */
function kept(n: Named, tc: number): number[] {
  const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr");
  return tcPr === undefined ? [] : children(n, tcPr).filter((c) => !MARKS.has(n.name[c] ?? ""));
}

/** The cell's properties with its width, span and merge as given, in schema order; `shd`: its fill, its own for null. */
function withSize(n: Named, tc: number, size: string, shd: string | null = null): string {
  const kids = kept(n, tc).filter((c) => shd === null || n.name[c] !== "w:shd");
  const of = (pick: (name: string) => boolean): string =>
    kids
      .filter((c) => pick(n.name[c] ?? ""))
      .map((c) => source(n, c))
      .join("");
  const rest = (x: string): boolean => !FIRST.includes(x) && !SIZE.has(x);
  const edges = of((x) => x === "w:tcBorders");
  return `${of((x) => FIRST.includes(x))}${size}${edges}${shd ?? ""}${of((x) => rest(x) && x !== "w:tcBorders")}`;
}

/**
 * Cell `tc`'s own look, which a new table's cell in its place takes: its borders, and what follows the fill in CT_TcPr
 * (no wrap, margins, text direction, fit, vertical alignment). Its width, span, merge and fill are the new table's.
 */
export function cellOwnLook(
  n: Named,
  tc: number,
): { readonly borders: string; readonly rest: string } {
  const kids = kept(n, tc).filter((c) => !FIRST.includes(n.name[c] ?? ""));
  const of = (pick: (name: string) => boolean): string =>
    kids
      .filter((c) => pick(n.name[c] ?? ""))
      .map((c) => source(n, c))
      .join("");
  return {
    borders: of((x) => x === "w:tcBorders"),
    rest: of((x) => !SIZE.has(x) && x !== "w:tcBorders" && x !== "w:shd"),
  };
}

/** A w:tcW of `value` in `unit`, in the prefix of element `el`'s part. */
export function widthMarkup(n: Named, el: number, unit: WidthUnit, value: number): string {
  const w = wAt(n.t, el);
  return `<${w.el("tcW")} ${w.el("w")}="${value}" ${w.el("type")}="${unit}"/>`;
}

/** A w:gridSpan over `span` grid columns, in the prefix of element `el`'s part; none for one column. */
export function spanMarkup(n: Named, el: number, span: number): string {
  const w = wAt(n.t, el);
  return span > 1 ? `<${w.el("gridSpan")} ${w.el("val")}="${span}"/>` : "";
}

/** A new cell's w:vMerge, beside cell `el`: it starts a merge down its column or goes on with one; none: "". */
export function downMarkup(n: Named, el: number, merge: "restart" | "continue" | null): string {
  if (merge === null) return "";
  const w = wAt(n.t, el);
  return merge === "restart" ? `<${w.el("vMerge")} ${w.el("val")}="restart"/>` : `<${w.el("vMerge")}/>`;
}

/** A new column's cell, shaped like cell `tc`: one grid column, no merge, its width the w:tcW `tcW`. */
export function cellProps(n: Named, tc: number, tcW: string, fill: string | null = null): string {
  return withSize(n, tc, tcW, fill === null ? null : shdMarkup(n, tc, fill));
}

/**
 * Cell `tc`'s properties spanning `span` grid columns, with the w:tcW `tcW`; with none, its width changed by `delta`
 * when it is a fixed dxa width.
 */
export function spanProps(
  n: Named,
  tc: number,
  span: number,
  delta: number,
  tcW: string | null = null,
): string {
  const w = wAt(n.t, tc);
  const kids = kept(n, tc);
  const own = kids.find((c) => n.name[c] === "w:tcW");
  const fixed = own !== undefined && (attr(n, own, "w", "type") ?? "dxa") === "dxa";
  const was = own === undefined ? null : Number(attr(n, own, "w", "w") ?? "0");
  const width =
    tcW !== null
      ? tcW
      : own === undefined
        ? ""
        : fixed && was !== null && Number.isFinite(was)
          ? widthMarkup(n, tc, "dxa", Math.max(0, was + delta))
          : source(n, own);
  const gridSpan = spanMarkup(n, tc, span);
  const merges = kids.filter((c) => n.name[c] === "w:hMerge" || n.name[c] === "w:vMerge");
  return withSize(n, tc, `${width}${gridSpan}${merges.map((c) => source(n, c)).join("")}`);
}

/** A w:tblGrid's children for these widths. */
export function gridMarkup(n: Named, tbl: number, widths: readonly number[]): string {
  const w = wAt(n.t, tbl);
  return widths.map((x) => `<${w.el("gridCol")} ${w.el("w")}="${x}"/>`).join("");
}
