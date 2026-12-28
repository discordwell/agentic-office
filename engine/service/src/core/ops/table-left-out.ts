// The first and last columns of its table that a row leaves out (w:gridBefore and w:gridAfter, ECMA-376 17.4.15 and
// 17.4.14), with the width that stands for them (w:wBefore, w:wAfter), kept in step with a column put in or taken out.
import { attr, child, children, type Named } from "../wml/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { elementRange } from "../xml/index.ts";
import type { GridRow } from "./table-grid.ts";
import { sum } from "./table-widths.ts";

/** How many columns a row leaves out before its first cell and after its last. */
export interface LeftOut {
  readonly before: number;
  readonly after: number;
}

/** Those four, and what the writer keeps or records itself (revisions/write/props.ts). */
const WRITTEN = ["w:gridBefore", "w:gridAfter", "w:wBefore", "w:wAfter", "w:ins", "w:del", "w:trPrChange"];
const FIRST = ["w:cnfStyle", "w:divId"];

/**
 * What a row's w:trPr holds once the row leaves out `next`, or null where it says that already; `grid`: the widths of
 * the table's columns then, which its fixed widths follow.
 */
export function leftOutProps(n: Named, row: GridRow, next: LeftOut, grid: readonly number[]): string | null {
  const trPr = child(n, row.w.at, "w:trPr");
  const w = wAt(n.t, row.w.at);
  const kept = trPr < 0 ? [] : children(n, trPr).filter((c) => !WRITTEN.includes(n.name[c] ?? ""));
  const source = (el: number): string => {
    const { from, to } = elementRange(n.t, el);
    return n.t.source.slice(from, to);
  };
  const count = (name: string, k: number): string => (k === 0 ? "" : `<${w.el(name)} ${w.el("val")}="${k}"/>`);
  const width = (name: string, k: number, columns: readonly number[]): string => {
    const had = trPr < 0 ? -1 : child(n, trPr, `w:${name}`);
    if (k === 0 || had < 0) return "";
    return attr(n, had, "w", "type") === "dxa" ? `<${w.el(name)} ${w.el("w")}="${sum(columns)}" ${w.el("type")}="dxa"/>` : source(had);
  };
  const { before, after } = next;
  const widths = [width("wBefore", before, grid.slice(0, before)), width("wAfter", after, after === 0 ? [] : grid.slice(-after))];
  const had = ["w:wBefore", "w:wAfter"].map((name) => (trPr < 0 ? -1 : child(n, trPr, name))).map((el) => (el < 0 ? "" : source(el)));
  if (before === row.skipped && after === row.after && widths.every((x, k) => x === had[k] || had[k] === "")) return null;
  const [first, rest] = [true, false].map((x) => kept.filter((c) => FIRST.includes(n.name[c] ?? "") === x).map(source));
  return [
    ...(first ?? []),
    count("gridBefore", before),
    count("gridAfter", after),
    ...widths,
    ...(rest ?? []),
  ].join("");
}
