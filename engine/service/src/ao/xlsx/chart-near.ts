// A nearer place for the charts that widen a sheet's page than under a long table, where a reader of the sheet's top
// does not come upon them. Beside the cells, right next to them or with the page turned, where all of it still reads;
// else a sheet of their own, for charts drawn since the file was first opened here: their lines in charts.md say all
// there is of them, where a chart another program drew would lose the look its line does not say.
import { type SheetModel, type WorkbookModel, DEFAULT_WIDTH } from "../../core/sml/index.ts";
import { formatA1 } from "@agentic-office/types";
import { printArea, printEstimate } from "../../core/printing/index.ts";
import { chartsPast, chartsWhole, chartWords, heightOf, isCut, moved, ROW_PT, withChart } from "./chart-room.ts";

/** Points of rows a reader sees of a sheet before scrolling, about. */
const SCREEN = 40 * ROW_PT;
/** The percent of its size a sheet still reads well at. */
const READABLE = 70;
/** Empty rows between two charts on a sheet of their own. */
const GAP = 1;
/** More columns than any chart is wide. */
const WIDE = 100;

export interface Near {
  /** The sheet with its charts, page and what else moves set so; without the charts that leave it. */
  readonly sheet: SheetModel;
  /** The words that put charts on a sheet of their own; "" where none leaves. */
  readonly away: string;
}

/** The charts of `s` drawn since the book was as in `began`. A copied sheet's came with it, so where it held any, only those of a sheet it held. */
export function drawnSince(began: WorkbookModel | null, s: SheetModel): ReadonlySet<number> {
  if (began === null) return new Set();
  const had = new Set(began.sheets.flatMap((x) => x.charts.map((c) => c.part)));
  if (had.size > 0 && !began.sheets.some((x) => x.key === s.key)) return new Set();
  return new Set(s.charts.flatMap((c) => (had.has(c.part) ? [] : [c.n])));
}

/** Whether a chart starts past the rows a reader sees first. */
function farDown(s: SheetModel, n: number): boolean {
  const top = s.charts.find((c) => c.n === n)?.at?.top ?? 1;
  let points = 0;
  for (let row = 1; row < top; row++) points += heightOf(s, row);
  return points > SCREEN;
}

/**
 * The sheet with charts `past` still beside its cells, in the first of these that reads with each chart whole, moved up
 * or down for that where a page ends in it: as they are, next to the cells; the page as it is, turned.
 */
function beside(model: WorkbookModel, s: SheetModel, past: ReturnType<typeof chartsPast>): SheetModel | null {
  const cells = printEstimate(model, { ...s, charts: [] });
  const next = cells.bare.last + 2;
  const [left, ...others] = new Set(past.map((c) => c.at.left));
  const closer =
    cells.spill !== null || left === undefined || left <= next || others.length > 0
      ? []
      : [past.reduce((x, c) => withChart(x, c.chart, moved(s, c.at, c.at.top, next, next + WIDE)), s)];
  for (const landscape of s.print.landscape ? [true] : [false, true])
    for (const x of [s, ...closer]) {
      const to = chartsWhole(model, { ...x, print: { ...x.print, landscape } }, false);
      const e = printEstimate(model, to);
      const stays = x.charts.every((c) => c.at?.left === to.charts.find((y) => y.n === c.n)?.at?.left);
      if (e.scale >= READABLE && stays && !e.charts.some((c) => isCut(e, c))) return to;
    }
  return null;
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The words that put those charts on a new sheet, one under the other: its line in book.md and theirs in charts.md. */
function ownSheet(model: WorkbookModel, s: SheetModel, past: ReturnType<typeof chartsPast>): string {
  const one = past.length === 1;
  const taken = new Set(model.sheets.map((x) => x.name.toLowerCase()));
  const base = one ? "Chart" : "Charts";
  let name = base;
  for (let k = 2; taken.has(name.toLowerCase()); k++) name = `${base} ${k}`;
  const blank: SheetModel = { ...s, cols: new Map(), rows: new Map(), defaultWidth: DEFAULT_WIDTH };
  let top = 1;
  const ats = past.map((c) => {
    const at = moved(s, c.at, top, 1, WIDE, blank);
    top = at.bottom + GAP + 1;
    return `\`at ${formatA1(at, null)}\``;
  });
  const ns = past.map((c) => String(c.chart));
  const [charts, lines] = one ? [`chart ${ns[0] ?? ""}`, "its line"] : [`charts ${listed(ns)}`, "their lines"];
  const numbered = one ? `\`chart:\` for \`chart ${ns[0] ?? ""}:\`` : "`chart:` for each one's number";
  return `${charts} on a sheet of ${one ? "its" : "their"} own (the line \`${model.sheets.length + 1}. ${name}\` in book.md, and ${lines} in charts.md moved under \`## ${name}\` with ${numbered} and ${listed(ats)})`;
}

/** Where the charts that widen the page of `s` go when their place under its cells is far down; null where it is not, or there is none nearer. */
export function nearer(model: WorkbookModel, s: SheetModel, drawn: ReadonlySet<number>): Near | null {
  const past = printArea(s) === null && s.cells.count > 0 ? chartsPast(model, s) : [];
  const under = past.length === 0 ? s : chartsWhole(model, s);
  if (!past.some((c) => farDown(under, c.chart))) return null;
  const side = beside(model, s, past);
  if (side !== null) return { sheet: side, away: "" };
  if (!past.every((c) => drawn.has(c.chart))) return null;
  const gone = new Set(past.map((c) => c.chart));
  return { sheet: { ...s, charts: s.charts.filter((c) => !gone.has(c.n)) }, away: ownSheet(model, s, past) };
}

/** The sheet with its charts where they print whole, nearer than under a long table where they can be, and the words that put them there. */
export function chartsPlaced(model: WorkbookModel, s: SheetModel, drawn: ReadonlySet<number>): { readonly sheet: SheetModel; readonly words: readonly string[] } {
  const near = nearer(model, s, drawn);
  const sheet = near?.away === "" ? near.sheet : chartsWhole(model, near?.sheet ?? s);
  return { sheet, words: [near?.away ?? "", chartWords(s, sheet)].filter((x) => x !== "") };
}
