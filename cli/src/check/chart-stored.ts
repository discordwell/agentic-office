// The figures and words a chart's own part stores against the cells they were read from (core/charts/data.ts): of a
// workbook, which Excel draws from its cells and a preview from what is stored; of a deck, whose own data sheet
// PowerPoint draws as soon as somebody opens it. Left out is what no person sees or nobody can tell: a rounding, a hidden
// row, a formula with no value, a name or a point the part never stored.
import { cut } from "@agentic-office/service/ao/check";
import { cacheDifferences, leavesHidden, pointShown, refCells, type CacheDifference, type ChartRead, type RefCells } from "@agentic-office/service/core/charts";
import type { CellModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import { formatA1 } from "@agentic-office/types";

/** Figures nearer than this share of the larger are one, rounded. */
const ROUNDED = 0.0005;

interface Source {
  readonly cells: RefCells;
  readonly row: number;
  readonly col: number;
  readonly cell: CellModel | undefined;
}

/** The cell a difference is on; null for a count of points. */
function sourceOf(read: ChartRead, book: WorkbookModel, d: CacheDifference): Source | null {
  const s = read.series[d.series];
  const ref = d.what === "name" ? s?.name?.ref : d.what === "category" ? s?.categories.ref : s?.values.ref;
  const r = ref == null || d.what === "count" ? null : refCells(book, ref);
  const at = r?.cells[d.point ?? 0];
  return r === null || at === undefined ? null : { cells: r, ...at, cell: r.sheet.cells.get(at.row, at.col) };
}

export interface Unlike {
  readonly what: CacheDifference["what"];
  /** `310 for "Thaw"`: what is drawn; and what the cell `at` holds. */
  readonly shown: string;
  readonly holds: string;
  readonly at: string;
}

const quoted = (v: string | number | null): string => (v === null || v === "" ? "nothing" : typeof v === "number" ? String(Number(v.toPrecision(7))) : `"${cut(v)}"`);
/** Some of the cells stand in a hidden row or column: the points stored are then fewer than the cells, and which is which is not said. */
const someHidden = ({ sheet, area: a }: RefCells): boolean =>
  [...sheet.rows].some(([r, x]) => x.hidden && r >= a.top && r <= a.bottom) || [...sheet.cols].some(([c, x]) => x.hidden && c >= a.left && c <= a.right);

/** Whether a reader would see two points as one. */
function alike(a: string | number | null, b: string | number | null): boolean {
  if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= ROUNDED * Math.max(Math.abs(a), Math.abs(b));
  // Nothing, a word where a figure belongs and 0 are drawn as one: no mark.
  const none = (v: string | number | null): boolean => typeof v !== "number" || v === 0;
  return none(a) && none(b);
}

/** Whether the cell of a name or a category holds words, or for a series' name nothing: the legend then says "Series1". */
const isWord = ({ what, holds }: CacheDifference): boolean => typeof holds === "string" || (what === "name" && holds === null);

/** Each figure or word the chart stores that its cells have otherwise, the figures first. */
export function unlikeCells(t: XmlTokens, read: ChartRead, book: WorkbookModel): Unlike[] {
  const hides = leavesHidden(t);
  const kept = cacheDifferences(read, book).flatMap((d): Unlike[] => {
    const from = sourceOf(read, book, d);
    if (from === null) return [];
    const { cells, row, col, cell } = from;
    if ((hides && someHidden(cells)) || (cell?.input.kind === "formula" && cell.cached === null)) return [];
    if (d.what === "value" ? alike(d.shown, d.holds) : typeof d.shown !== "string" || !isWord(d) || d.shown === "") return [];
    const s = read.series[d.series];
    // A script stores a date there as its bare number, so the cell's own words go before what is stored.
    const category = d.what !== "value" || d.point === null || s === undefined ? null : (pointShown(book, s.categories, d.point)?.trim() || (s.categories.points[d.point] ?? null));
    const at = formatA1({ top: row, bottom: row, left: col, right: col }, null);
    return [{ what: d.what, shown: `${quoted(d.shown)}${typeof category === "string" ? ` for ${quoted(category)}` : ""}`, holds: quoted(d.holds), at }];
  });
  return kept.toSorted((a, b) => Number(b.what === "value") - Number(a.what === "value"));
}
