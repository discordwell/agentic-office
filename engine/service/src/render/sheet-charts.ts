// A workbook's charts on the printed pages. The converter draws a chart whole on every page it spans, offset and
// clipped there, so its frame has one size on each such page and runs past the edge of at least one: a chart found
// so on two pages is split across them. A chart whose title no page shows whole is not looked for. A chart that
// draws nothing in its plot: on a page that shows its title and, below it, its category labels on one baseline, no
// shape between them is filled or stroked in a colour; a chart whose series the file colours grey is left out,
// since its marks would draw in no colour.
import type { LayoutNote } from "@agentic-office/contracts/render";
import type { Rect } from "@agentic-office/types";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { normal } from "./pages.ts";

export interface SheetChart {
  readonly sheet: string;
  readonly title: string;
  /** The category labels as text, which the axis prints under the plot; null where the empty-plot rule does not
   * apply: not a column, line or area chart of text categories, or a series coloured grey. */
  readonly categories: readonly string[] | null;
}

/** Of its category labels, at least this many are found on the page before the plot is bounded by them. */
const LABELS = 2;
/** A colour whose channels differ by more than this is a colour, not a grey of the grid, the axes or the text. */
const CHROMA = 40;
/** Two frames whose sides differ by less than this, in points, are one frame drawn again. */
const SAME = 0.5;

export function chromatic(hex: string | null): boolean {
  if (hex === null) return false;
  const c = [1, 3, 5].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
  return Math.max(...c) - Math.min(...c) > CHROMA;
}

const centre = (r: Rect): { x: number; y: number } => ({
  x: (r.x0 + r.x1) / 2,
  y: (r.top + r.bottom) / 2,
});
const inside = (r: Rect, box: Rect): boolean =>
  r.x0 >= box.x0 && r.x1 <= box.x1 && r.top >= box.top && r.bottom <= box.bottom;
/** A rect's centre, as a rect of no size. */
const point = (r: Rect): Rect => {
  const c = centre(r);
  return { x0: c.x, top: c.y, x1: c.x, bottom: c.y };
};
const area = (r: Rect): number => (r.x1 - r.x0) * (r.bottom - r.top);
const sameSize = (a: Rect, b: Rect): boolean =>
  Math.abs(a.x1 - a.x0 - (b.x1 - b.x0)) < SAME &&
  Math.abs(a.bottom - a.top - (b.bottom - b.top)) < SAME;
/** A drawing that runs past the page's edge: the converter drew it whole and the page cut it. */
const cutByPage = (r: Rect, p: DrawnPage): boolean =>
  r.x0 < 0 || r.top < 0 || r.x1 > p.w || r.bottom > p.h;

/** A page's filled or stroked shapes, and those in a colour: a chart's bars, lines and areas. */
const shapes = (p: DrawnPage): Rect[] =>
  p.objects
    .filter((o) => o.kind === "path" && (o.fill !== null || o.stroke !== null))
    .map((o) => o.rect);
const marks = (p: DrawnPage): Rect[] =>
  p.objects
    .filter((o) => o.kind !== "text" && (chromatic(o.fill) || chromatic(o.stroke)))
    .map((o) => o.rect);

/** The page's lines but those inside a drawing the page cuts, which are a chart's or a shape's, not a cell's. */
export function cellLines(p: DrawnPage, lines: readonly DrawnLine[]): DrawnLine[] {
  const cut = shapes(p).filter((r) => cutByPage(r, p));
  return lines.filter((l) => !cut.some((r) => inside(l.rect, r)));
}

/**
 * How many of the labels a line is made of, with no other word in it: labels as evenly apart as the words of a line
 * drawn out to both edges are read as one line. 0 for any other line.
 */
function labelsIn(line: DrawnLine, wanted: ReadonlySet<string>): number {
  const text = normal(line.text);
  const upTo: (number | undefined)[] = [0];
  for (let end = 1; end <= text.length; end++)
    for (const label of wanted) {
      const before = upTo[end - label.length];
      if (before !== undefined && text.endsWith(label, end)) upTo[end] = Math.max(upTo[end] ?? 0, before + 1);
    }
  return upTo[text.length] ?? 0;
}

/** The plot between the chart's title and its category labels on this page, or null when the page does not show
 * them. */
function plotOn(
  lines: readonly DrawnLine[],
  chart: SheetChart,
  categories: readonly string[],
): Rect | null {
  const title = lines.find((l) => normal(l.text) === normal(chart.title));
  if (title === undefined) return null;
  const wanted = new Set(categories.map(normal).filter((c) => c !== ""));
  // A column or line chart's labels share one baseline; the same words down a table's column do not.
  const rows = new Map<number, { count: number; lines: DrawnLine[] }>();
  for (const l of lines) {
    const count = l.rect.top > title.rect.bottom ? labelsIn(l, wanted) : 0;
    const row = rows.get(Math.round(l.base));
    if (count > 0) rows.set(Math.round(l.base), { count: count + (row?.count ?? 0), lines: [...(row?.lines ?? []), l] });
  }
  const best = [...rows.values()].sort((a, b) => b.count - a.count)[0];
  if (best === undefined || best.count < Math.min(LABELS, wanted.size)) return null;
  const labels = best.lines;
  return {
    x0: Math.min(...labels.map((l) => l.rect.x0)),
    top: title.rect.bottom,
    x1: Math.max(...labels.map((l) => l.rect.x1)),
    bottom: Math.min(...labels.map((l) => l.rect.top)),
  };
}

function emptyPlot(p: DrawnPage, lines: readonly DrawnLine[], chart: SheetChart): LayoutNote[] {
  const plot = chart.categories === null ? null : plotOn(lines, chart, chart.categories);
  if (plot === null) return [];
  if (marks(p).some((r) => inside(point(r), plot))) return [];
  return [
    {
      kind: "empty_chart",
      page: p.page,
      text: `page ${p.page}: the chart ${JSON.stringify(chart.title)} shows no bar, line or area on this page: nothing between its title and its category labels is drawn in a colour`,
    },
  ];
}

/** The rects whose centre is inside a frame, placed from its top left corner. */
const placedIn = (all: readonly Rect[], frame: Rect): Rect[] =>
  all
    .filter((r) => inside(point(r), frame))
    .map((r) => ({
      x0: r.x0 - frame.x0,
      top: r.top - frame.top,
      x1: r.x1 - frame.x0,
      bottom: r.bottom - frame.top,
    }));
/** Every one of `mine` is among `there`, at its place. */
const holds = (there: readonly Rect[], mine: readonly Rect[]): boolean =>
  mine.every((r) =>
    there.some(
      (s) => sameSize(r, s) && Math.abs(r.x0 - s.x0) < SAME && Math.abs(r.top - s.top) < SAME,
    ),
  );

/** The pages a chart is drawn on, by its frame: the smallest shape around its title where a page shows it whole. */
function framePages(
  pages: readonly DrawnPage[],
  body: readonly (readonly DrawnLine[])[],
  chart: SheetChart,
  own: (page: number) => boolean,
): number[] | null {
  for (const p of pages.filter((x) => own(x.page))) {
    const title = (body[p.page - 1] ?? []).find((l) => normal(l.text) === normal(chart.title));
    if (title === undefined) continue;
    const frame = shapes(p)
      .filter((r) => inside(title.rect, r))
      .sort((a, b) => area(a) - area(b))[0];
    if (frame === undefined) return null;
    const mine = placedIn(marks(p), frame);
    // The title's page, and each page that cuts a frame of its size holding the chart's coloured marks at their
    // places: an equal chart drawn elsewhere holds other bars.
    const copy = (q: DrawnPage): boolean =>
      shapes(q).some(
        (r) => sameSize(r, frame) && cutByPage(r, q) && holds(placedIn(marks(q), r), mine),
      );
    return pages.filter((q) => q === p || (own(q.page) && copy(q))).map((q) => q.page);
  }
  return null;
}

const listed = (pages: readonly number[]): string =>
  pages.length === 2
    ? `${pages[0]} and ${pages[1]}`
    : `${pages.slice(0, -1).join(", ")} and ${pages.at(-1)}`;

export function chartNotes(
  pages: readonly DrawnPage[],
  body: readonly (readonly DrawnLine[])[],
  charts: readonly SheetChart[],
  sheetOf: (page: number) => string | null,
): LayoutNote[] {
  const out: LayoutNote[] = [];
  for (const chart of charts) {
    for (const p of pages) {
      const sheet = sheetOf(p.page);
      if (sheet === null || sheet === chart.sheet)
        out.push(...emptyPlot(p, body[p.page - 1] ?? [], chart));
    }
    // A split is told only where the pages are known to be the chart's sheet's.
    const on = framePages(pages, body, chart, (page) => sheetOf(page) === chart.sheet);
    if (on === null || on.length < 2) continue;
    out.push({
      kind: "chart_split",
      page: on[0] ?? null,
      text: `the chart ${JSON.stringify(chart.title)} on sheet ${JSON.stringify(chart.sheet)} is split across pages ${listed(on)}`,
    });
  }
  return out;
}
