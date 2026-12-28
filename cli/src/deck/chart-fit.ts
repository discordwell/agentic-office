// A chart's text that no longer fits its place after a save set its sizes. An estimate from the deck's body font's
// widths and the chart's box, as a viewer lays a chart out: a title wider than the chart breaks onto more lines; a
// category label's longest word wider than its category's share of the plot is turned or left out; a legend above or
// below wider than the chart takes more rows, and one at a side takes its width from the plot; a data label wider than
// its bar runs into its neighbour's. A part is named when it fit before the save and not now.
import type { FaceMetrics } from "@agentic-office/contracts";
import { packMetrics } from "@agentic-office/service/core/fit";
import {
  allPieces,
  EMPTY_POINT,
  parseSlide,
  type ChartNode,
  type InchBox,
} from "@agentic-office/service/ao/deck";
import type { Change } from "@agentic-office/deck/change";
import { sizesOf } from "@agentic-office/deck/diff-chart-look";
import { knownOf, type DeckBase, type Layout } from "@agentic-office/deck/folder";
import { isChartLook } from "@agentic-office/deck/held-look";

/** The chart area's inner margin, each side, in inches (inference: what viewers leave around a chart's parts). */
const PAD = 0.1;
/** A bar's gap to the next category as a share of its width, c:gapWidth's default 150 (ECMA-376 21.2.2.75). */
const GAP = 1.5;
/** A line of text's height as a share of its size. */
const LINE = 1.2;

interface Drawn {
  readonly box: InchBox;
  readonly label: string;
  readonly chart: ChartNode;
}

/** A chart's inner size and texts, with the sizes its line names. */
interface Plot {
  readonly m: FaceMetrics;
  readonly w: number;
  readonly h: number;
  readonly sizes: ReadonlyMap<string, number>;
  readonly cats: readonly string[];
  readonly values: readonly string[];
  readonly names: readonly string[];
}

const inch = (v: number): string => v.toFixed(2);

function widthOf(m: FaceMetrics, text: string, pt: number): number {
  let units = 0;
  for (const ch of text) units += m.advance(ch.codePointAt(0) ?? 0x20) ?? m.unitsPerEm / 2;
  return ((units / m.unitsPerEm) * pt) / 72;
}

/** The widest of the texts at the size, with the text. */
function widest(m: FaceMetrics, texts: readonly string[], pt: number): { w: number; text: string } {
  return texts
    .map((text) => ({ w: widthOf(m, text, pt), text }))
    .reduce((a, b) => (b.w > a.w ? b : a), { w: 0, text: "" });
}

function titleMisfit(p: Plot, said: string, out: Map<string, string>): void {
  const pt = p.sizes.get("title");
  const w = pt === undefined || said === "" ? 0 : widthOf(p.m, said, pt);
  if (w > p.w)
    out.set(
      "title",
      `at ${pt ?? 0} pt it is ${inch(w)} in wide on one line in a chart ${inch(p.w)} in wide, so it breaks onto ${Math.ceil(w / p.w)} lines`,
    );
}

/** The legend's misfit, and the width it takes from the plot when it sits at a side. */
function legendMisfit(
  p: Plot,
  entries: readonly string[],
  side: boolean,
  out: Map<string, string>,
): number {
  const pt = p.sizes.get("legend");
  if (pt === undefined) return 0;
  // An entry is its key, about one and a half times the size wide, then its name.
  const each = entries.map((n) => widthOf(p.m, n, pt) + (pt / 72) * 1.5);
  const all = each.reduce((a, b) => a + b, 0) + (pt / 72) * Math.max(0, each.length - 1);
  const wide = Math.max(0, ...each);
  if (!side && all > p.w)
    out.set(
      "legend",
      `at ${pt} pt it is ${inch(all)} in wide in a chart ${inch(p.w)} in wide, so it takes ${Math.ceil(all / p.w)} rows from the plot`,
    );
  if (side && wide > p.w / 3)
    out.set(
      "legend",
      `at ${pt} pt it takes ${inch(wide)} in of the chart's ${inch(p.w)} in width from the plot`,
    );
  return side ? wide : 0;
}

/** The category labels and data labels of a chart with axes: across for columns, lines and areas, down for bars. */
function categoryMisfits(p: Plot, d: Drawn, side: number, out: Map<string, string>): void {
  const across = !/\bbar\b/u.test(d.label);
  const [cat, val, labels] = ["category axis", "value axis", "data labels"].map((k) =>
    p.sizes.get(k),
  );
  if (p.cats.length === 0) return;
  const axis = val === undefined ? 0 : widest(p.m, p.values, val).w + PAD;
  const tall = val === undefined ? 0 : (val * LINE) / 72 + PAD;
  const slot = (across ? p.w - axis - side : p.h - tall) / p.cats.length;
  if (cat !== undefined && across) {
    const word = widest(
      p.m,
      p.cats.flatMap((c) => c.split(/\s+/u)),
      cat,
    );
    if (word.w > slot)
      out.set(
        "category axis",
        `at ${cat} pt "${word.text}" is ${inch(word.w)} in wide and a category has ${inch(slot)} in, so a viewer turns the labels or leaves some out`,
      );
  }
  if (cat !== undefined && !across && (cat * LINE) / 72 > slot)
    out.set(
      "category axis",
      `at ${cat} pt a label is ${inch((cat * LINE) / 72)} in tall and a category has ${inch(slot)} in, so a viewer leaves some out`,
    );
  if (labels === undefined || !/\bclustered\b/u.test(d.label)) return;
  const bar = slot / (Math.max(1, p.names.length) + GAP);
  const need = across ? widest(p.m, p.values, labels).w : (labels * LINE) / 72;
  if (need > bar)
    out.set(
      "data labels",
      `at ${labels} pt a label is ${inch(need)} in ${across ? "wide" : "tall"} over a bar ${inch(bar)} in ${across ? "wide" : "thick"}, so neighbours' labels run into each other`,
    );
}

/** What does not fit, by part, for a chart drawn at its box and the sizes its line names. */
function misfits(m: FaceMetrics, d: Drawn): Map<string, string> {
  const out = new Map<string, string>();
  const sizes = sizesOf(d.chart.sizes?.text ?? "");
  if ("bad" in sizes) return out;
  const cats = d.chart.categories?.list ?? [];
  const names = d.chart.series.map((s) => s.name);
  const p: Plot = {
    m,
    w: d.box.w - 2 * PAD,
    h: d.box.h - 2 * PAD,
    sizes,
    cats,
    values: d.chart.series.flatMap((s) => s.values).filter((v) => v !== EMPTY_POINT),
    names,
  };
  const pie = /\b(?:pie|doughnut)\b/u.test(d.label);
  titleMisfit(p, d.chart.title?.text ?? "", out);
  const side = legendMisfit(
    p,
    pie ? cats : names,
    /left|right/u.test(d.chart.legend?.text ?? ""),
    out,
  );
  if (!pie) categoryMisfits(p, d, side, out);
  return out;
}

/** The deck's body font's widths, from theme.md's first theme; a sans face's where the pack holds no such face. */
function bodyFace(theme: string): FaceMetrics {
  const name = / · body font ([^·(\n]+?)(?: \(| ·|$)/mu.exec(theme)?.[1] ?? "Calibri";
  return packMetrics().face(name.trim(), false, false, null).metrics;
}

function drawnIn(text: string, base: DeckBase, anchor: string): Drawn | null {
  const doc = parseSlide(text, knownOf(base), base.layouts);
  const p = allPieces(doc.pieces).find((x) => x.anchor === anchor);
  return p?.box == null || p.chart === null ? null : { box: p.box, label: p.label, chart: p.chart };
}

/** The receipt's lines: each part of a chart the save resized whose text fit before and does not now. */
export function chartFitLines(base: DeckBase, disk: Layout, written: readonly Change[]): string[] {
  const m = bodyFace(disk.files.get("theme.md")?.text ?? "");
  const lines = written.filter(isChartLook).flatMap((c) => {
    const anchor = typeof c.op.chart === "string" ? c.op.chart : "";
    const was = base.slides.find((s) => s.anchor === c.slide);
    const now = disk.base.slides.find((s) => s.anchor === c.slide);
    const before = was === undefined ? null : drawnIn(base.files[was.file] ?? "", base, anchor);
    const after =
      now === undefined ? null : drawnIn(disk.files.get(now.file)?.text ?? "", disk.base, anchor);
    if (now === undefined || after === null) return [];
    const had = before === null ? new Map<string, string>() : misfits(m, before);
    const line = after.chart.sizes?.line ?? c.at.line ?? 0;
    // Labels new to a chart are looked at by the save that draws them (chart-crowd.ts).
    const fresh = "labels" in c.op;
    return [...misfits(m, after)]
      .filter(([part]) => !had.has(part) && !(fresh && part === "data labels"))
      .map(([part, why]) => `- ${now.file} line ${line} {${anchor}} ${part}: ${why}`);
  });
  // Several changes of one chart's look each find the same.
  return [...new Set(lines)];
}
