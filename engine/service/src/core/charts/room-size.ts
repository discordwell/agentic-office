// How large the words of a new chart are drawn on a slide: as large as a chart that size can carry and its own words
// fit, since a room reads them from its far wall. A chart of half the slide or more takes 16 to 18 pt where its category
// names keep to two lines under their columns and its value labels to their own column, and less where they do not.
import { renderNumber } from "../sml/index.ts";
import type { NewChart } from "./new.ts";

/** Text sizes in hundredths of a point: the axes', labels' and legend's, and the title's. */
export interface ChartSizes {
  readonly text: number;
  readonly title: number;
}

const IN = 914_400;
/** The width of a character of a proportional face, a share of its size, and the height of a line of words. */
const [CHAR, LINE] = [0.53, 1.3];
/** What a value axis, its numbers and the margins take of a chart's width, in inches; and a legend and the axis of its height. */
const [BESIDE, UNDER] = [0.9, 1];

const wide = (words: string, pt: number): number => (words.length * CHAR * pt) / 72;
const longest = (names: readonly string[], pt: number): number => Math.max(0, ...names.map((n) => wide(n, pt)));

/** The marks a value axis draws along its length, about. */
const MARKS = 9;

/** The chart's values, as its format shows them. */
function valueWords(c: NewChart): string[] {
  return c.series.flatMap((s) =>
    s.values.points.flatMap((v) => {
      if (v === null) return [];
      const shown = renderNumber({ kind: "number", n: v }, c.numberFormat ?? s.values.formatCode ?? "General", false);
      return ["shown" in shown ? shown.shown : String(v)];
    }),
  );
}

/** Whether every word of the chart stands clear of the next at this size. */
function fits(c: NewChart, pt: number, w: number, h: number): boolean {
  const names = (c.categories?.points ?? []).map(String);
  const n = Math.max(names.length, 1);
  const stacked = c.stack != null;
  const each = stacked ? 1 : Math.max(c.series.length, 1);
  if (c.kind === "bar") {
    const row = (h - UNDER) / n;
    const beside = longest(names, pt);
    // A value axis runs across, its numbers one beside the next.
    const across = c.onLabels === true ? 0 : longest(valueWords(c), pt) * MARKS;
    return row >= (LINE * pt * (c.labels === true ? each : 1)) / 72 && beside <= w * 0.36 && across <= w - beside - 0.4;
  }
  if (c.kind === "column" || c.kind === "line" || c.kind === "area") {
    const slot = (w - (c.onLabels === true ? 0.4 : BESIDE)) / n;
    const words = names.flatMap((name) => name.split(/\s+/u));
    const label = c.labels === true ? longest(valueWords(c), pt) : 0;
    // A column's gap is most of its width: a label of its own may stand over both.
    const own = c.kind === "column" && !stacked ? (slot * 0.92) / (each > 1 ? each + 0.4 : 1) : slot;
    return longest(words, pt) <= slot * 0.95 && names.every((name) => wide(name, pt) <= slot * 1.8) && label <= own;
  }
  return true;
}

/** The sizes a chart this large may take, the largest first; none for one smaller than half the slide. */
function sizesFor(w: number, h: number): readonly ChartSizes[] {
  const whole = w >= 8 && h >= 4.2;
  const half = w * h >= 24 && w >= 5.5 && h >= 3.3;
  return [...(whole ? [{ text: 1800, title: 2000 }] : []), ...(half ? [{ text: 1600, title: 1800 }, { text: 1400, title: 1600 }] : [])];
}

/** The sizes of a slide's chart that fills half the slide or more, the least where its words fit none; null for a smaller one. */
export function roomSizes(c: NewChart): ChartSizes | null {
  if (c.book === null || c.width === undefined) return null;
  const [w, h] = [c.width / IN, c.height / IN];
  const all = sizesFor(w, h);
  return all.find((s) => fits(c, s.text / 100, w, h)) ?? all.at(-1) ?? null;
}
