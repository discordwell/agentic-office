// A workbook's chart that reads its table one row off: labels that begin at the heading while the values begin under it,
// so that each value stands under the name of the one before it, or the reverse; or the heading read as the first value,
// a place with nothing in it; or the first figure read as the series' name, and drawn nowhere. Said only where the row is
// a heading for sure: words over the labels and over the values, nothing above them, and figures alone below.
import { cut } from "@agentic-office/service/ao/check";
import { cellPoint, refCells, type ChartRead, type RefCells } from "@agentic-office/service/core/charts";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import type { ChartFault } from "@agentic-office/service/ao/found";

export interface Line {
  readonly of: RefCells;
  /** Whether it runs down a column; else along a row. */
  readonly down: boolean;
  /** Its first and last row, or column. */
  readonly from: number;
  readonly to: number;
}

/** The cells of a range one column wide or one row high; null for another. */
export function lineOf(book: WorkbookModel, ref: string | null): Line | null {
  const of = ref === null ? null : refCells(book, ref);
  if (of === null) return null;
  const { top, bottom, left, right } = of.area;
  if (left === right && bottom > top) return { of, down: true, from: top, to: bottom };
  return top === bottom && right > left ? { of, down: false, from: left, to: right } : null;
}

export type Point = string | number | null;
/** What the cell of a line's column, or row, holds at a place along it, which may lie outside the line. */
export function heldAt({ of, down }: Line, i: number): Point {
  const cell = down ? of.sheet.cells.get(i, of.area.left) : of.sheet.cells.get(of.area.top, i);
  return cell === undefined ? null : cellPoint(cell);
}
export const named = ({ of, down }: Line, from: number, to: number): string =>
  formatA1(down ? { ...of.area, top: from, bottom: to } : { ...of.area, left: from, right: to }, null);

const shown = (v: Point): string => (v === null ? "nothing" : typeof v === "number" ? String(v) : `"${cut(v)}"`);
export const words = (v: Point): v is string => typeof v === "string" && /\p{L}/u.test(v);

/** The place is a heading of the values: words, seen, with nothing above them and nothing but figures after them. */
function heads(values: Line, at: number): boolean {
  const { sheet } = values.of;
  const hidden = (values.down ? sheet.rows.get(at) : sheet.cols.get(at))?.hidden === true;
  if (hidden || !words(heldAt(values, at)) || (at > 1 && heldAt(values, at - 1) !== null)) return false;
  const under = Array.from({ length: values.to - at }, (_, i) => heldAt(values, at + 1 + i)).filter((v) => v !== null);
  return under.length > 1 && under.every((v) => typeof v === "number");
}

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank">;

/** The labels begin a place before the values, or after: each value stands under a name that is not its own. */
function oneOff(values: Line, labels: Line, head: number): Said | null {
  if (Math.abs(labels.from - values.from) !== 1 || !words(heldAt(labels, head))) return null;
  const under = heldAt(labels, labels.from + (head + 1 - values.from));
  const [what, wrong] = labels.from === head ? ["labels", labels] as const : ["values", values] as const;
  return {
    what: "one off",
    seen: `its labels stand one place off its values: the value of ${shown(heldAt(labels, head + 1))} (${named(values, head + 1, head + 1)}) stands under ${shown(under)}`,
    fix: `Read its ${what} from ${named(wrong, head + 1, wrong.to)}, without the heading`,
    rank: 1,
  };
}

function headingDrawn(values: Line, labels: Line | null, head: number): Said {
  const both = labels === null ? "" : ` and its labels from ${named(labels, head + 1, labels.to)}`;
  return {
    what: "heading drawn",
    seen: `it takes the heading ${shown(heldAt(values, head))} (${named(values, head, head)}) for its first value, a place with nothing in it`,
    fix: `Read its values from ${named(values, head + 1, values.to)}${both}`,
    rank: 2,
  };
}

/** The series is named by the figure that stands between the heading and its values, as openpyxl reads a range from its first row on. */
function namedByFigure(values: Line, labels: Line | null, name: Line["of"] | null): Said | null {
  const head = values.from - 2;
  if (head < 1 || labels === null || name === null || name.sheet !== values.of.sheet) return null;
  const { top, left } = name.area;
  if ((values.down ? top : left) !== head + 1 || (values.down ? left : top) !== (values.down ? values.of.area.left : values.of.area.top)) return null;
  const first = heldAt(values, head + 1);
  if (typeof first !== "number" || !heads(values, head) || !words(heldAt(labels, head)) || heldAt(labels, head + 1) === null) return null;
  return {
    what: "figure as name",
    seen: `it takes the figure ${shown(first)} (${named(values, head + 1, head + 1)}) for its series' name and does not draw it`,
    fix: `Name the series by ${named(values, head, head)}, and read its values from ${named(values, head + 1, values.to)} and its labels from ${named(labels, head + 1, labels.to)}`,
    rank: 1,
  };
}

/** The kinds whose labels stand one to a value, in order. */
export const LABELLED: RegExp = /^(?:bar|line|area|pie|doughnut|radar)(?:3D)?Chart$/u;

function ofSeries(values: Line, labels: Line | null): Said | null {
  const beside = labels !== null && labels.down === values.down && labels.of.sheet === values.of.sheet ? labels : null;
  const head = Math.min(values.from, beside?.from ?? values.from);
  if (!heads(values, head)) return null;
  return beside === null || beside.from === values.from ? headingDrawn(values, beside, head) : oneOff(values, beside, head);
}

/** What is wrong with where the first series that is so begins; null where each begins under its heading. */
export function readsHeading(read: ChartRead, book: WorkbookModel): Said | null {
  for (const s of read.series) {
    const values = LABELLED.test(read.plots[s.plot]?.local ?? "") ? lineOf(book, s.values.ref) : null;
    const labels = lineOf(book, s.categories.ref);
    const name = s.name?.ref === undefined || s.name.ref === null ? null : refCells(book, s.name.ref);
    const said = values === null ? null : (namedByFigure(values, labels, name) ?? ofSeries(values, labels));
    if (said !== null) return said;
  }
  return null;
}
