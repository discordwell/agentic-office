// The size a bar chart's value labels are drawn at. A label is as tall as its text, so on bars lying across two of them
// print over each other where the bars are thinner; on columns it is as wide as its number, so two of near heights run
// together where the columns are narrower. Labels new to a chart are drawn as large as the chart's other text where its
// bars leave room, else as large as they do, down to 8 points; and where 8 points still do not fit, how much more frame
// would. An estimate, from Calibri's widths and the parts a viewer lays around the plot.
import { emsOf, nearFace } from "../fit/near.ts";
import { attr, int, kid } from "../sml/xml.ts";
import { renderNumber } from "../sml/numfmt.ts";
import { childElements } from "../xml/access.ts";
import { spliceXml } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { floorOf } from "./floor.ts";
import { valueFormatsOf } from "./format.ts";
import type { ChartRead } from "./model.ts";
import { CHART, readChart } from "./read.ts";
import { labelledSeries } from "./series-labels.ts";
import { chartTextSizes, sizeSet, textSplices, type ChartTextSize } from "./text-sizes.ts";

/** A chart's frame, in points. */
export interface Frame {
  readonly w: number;
  readonly h: number;
}
export const EMU_PT = 12_700;

/** The least size a label is drawn at, in hundredths of a point. */
const LEAST = 800;
const STEP = 50;
/** What a viewer leaves around a chart's parts, in points, and a line of text's height as a share of its size. */
const PAD = 7;
const LINE = 1.2;
/** When two labels touch: nearer than this share of their size, one above the other, and than this share of their widths side by side. */
interface Touch {
  readonly line: number;
  readonly side: number;
  /** Two on lying bars touch only where their figures meet along the bars too; else a figure higher than its bar is crowded enough. */
  readonly meet?: true;
}
/** What a figure needs to stand clear of the one above it. */
const CLEAR: Touch = { line: 0.95, side: 1 };
/** What two figures side by side need so as not to read as one, in a frame grown for them. */
const APART: Touch = { line: 1, side: 1.25 };
/** Figures, 0.64 of their size tall, that run into each other in anybody's eyes. */
const OVER: Touch = { line: 0.6, side: 0.85, meet: true };
/** The most a frame is grown, as a share of itself. */
const MOST = 4;

/** A text's width in points at `sz` hundredths of a point. */
const wide = (text: string, sz: number): number => (emsOf(text, nearFace("Calibri", false, false)) * sz) / 100;

/** The bars of a chart whose values are labelled, and what is left for them. */
interface Bars {
  /** They stand up, side by side along the width; else they lie, one above the other. */
  readonly up: boolean;
  readonly categories: number;
  /** What the frame's other parts take from the length its bars share, and from the length they grow along. */
  readonly beside: number;
  readonly along: number;
  /** The bars of a category, as shares of one bar: the first's place to the next's, and a category's whole. */
  readonly next: number;
  readonly whole: number;
  /** The labelled series by their places in the category, each with its values and their texts. */
  readonly series: readonly { readonly at: number; readonly values: readonly (number | null)[]; readonly texts: readonly string[] }[];
  readonly size: ChartTextSize;
  /** Where its scale begins at the most: at 0 unless it is told, or its values are all so high that a viewer cuts it. */
  readonly floor: number;
}

const val = (t: XmlTokens, el: number, name: string): number | null => {
  const k = kid(t, el, name, CHART);
  return k === undefined ? null : int(attr(t, k, "val"));
};

function barsOf(t: XmlTokens, read: ChartRead): Bars | null {
  const plot = read.plots.find((p) => p.local === "barChart");
  if (plot === undefined || plot.stack !== null) return null;
  const labelled = labelledSeries(t, read);
  const sizes = chartTextSizes(t, read);
  const size = sizes.find((s) => s.part === "data labels");
  const mine = read.series.map((s, i) => ({ s, on: labelled[i] === true })).filter(({ s }) => childElements(t, plot.el).includes(s.el));
  if (size === undefined || !mine.some((m) => m.on)) return null;
  const dir = kid(t, plot.el, "barDir", CHART);
  const up = dir === undefined || attr(t, dir, "val") !== "bar";
  const f = valueFormatsOf(t, read);
  const code = f.labels ?? f.axis ?? f.own;
  const shown = (n: number | null): string => {
    if (n === null) return "";
    const r = renderNumber({ kind: "number", n }, code, read.date1904);
    return "shown" in r ? r.shown : String(n);
  };
  const values = mine.map(({ s }) => s.values.points.map((v) => (typeof v === "number" ? v : null)));
  const pt = (part: string): number => sizes.find((s) => s.part === part)?.sz ?? 0;
  const line = (part: string, more: number): number => (pt(part) === 0 ? 0 : (pt(part) / 100) * LINE + more);
  const side = read.legend === "l" || read.legend === "r" || read.legend === "tr";
  const names = Math.max(...read.series.map((s) => wide(s.name?.text ?? "", pt("legend"))), 0);
  const legend = pt("legend") === 0 ? 0 : side ? names + (pt("legend") / 100) * 1.5 + PAD : line("legend", PAD);
  const ticks = pt("value axis") === 0 ? 0 : up ? Math.max(...values.flat().map((v) => wide(shown(v), pt("value axis")))) + PAD : line("value axis", 4);
  const top = line("title", PAD);
  const beside = 2 * PAD + ticks + line("value axis title", 4) + (up === side ? legend : 0) + (up ? 0 : top);
  const named = pt("category axis") === 0 ? 0 : Math.max(...(read.series[0]?.categories.points ?? []).map((n) => wide(String(n ?? ""), pt("category axis"))), 0) + PAD;
  const over = 1 - (val(t, plot.el, "overlap") ?? 0) / 100;
  return {
    up,
    categories: Math.max(...mine.map(({ s }) => s.values.count), 1),
    beside,
    along: 2 * PAD + (up ? line("category axis", 4) : named) + line("category axis title", 4) + (up === side ? 0 : legend) + (up ? top : 0),
    next: over,
    whole: 1 + (mine.length - 1) * over + (val(t, plot.el, "gapWidth") ?? 150) / 100,
    series: mine.flatMap(({ on }, i) => (on ? [{ at: i, values: values[i] ?? [], texts: (values[i] ?? []).map(shown) }] : [])),
    size,
    floor: floorOf(read.axes.find((a) => a.kind === "value"), values.flat().filter((v) => v !== null)),
  };
}

/** Whether two labels at `sz` print over each other in the frame, on a scale from `floor`. */
function touch(b: Bars, frame: Frame, sz: number, by: Touch = { line: LINE, side: 1.12 }, floor = 0): boolean {
  const [span, grown] = b.up ? [frame.w - b.beside, frame.h - b.along] : [frame.h - b.beside, frame.w - b.along];
  const slot = Math.max(span, 1) / b.categories;
  const bar = slot / b.whole;
  const line = (sz / 100) * by.line;
  const top = Math.max(...b.series.flatMap((s) => s.values.map((v) => Math.abs(v ?? 0))), 0) - floor || 1;
  // A category with no value in a series has no figure there, as where one bar alone is given another colour.
  const labels = b.series
    .flatMap((s) => s.values.map((v, c) => ({ x: slot * c + bar * s.at * b.next, y: v === null ? null : (v / top) * Math.max(grown, 1), w: wide(s.texts[c] ?? "", sz) })))
    .filter((l): l is { x: number; y: number; w: number } => l.y !== null)
    .toSorted((p, q) => p.x - q.x);
  if (!b.up)
    return labels.some((l, i) => {
      for (let j = i + 1; j < labels.length; j++) {
        const m = labels[j];
        if (m === undefined || m.x - l.x >= line) return false;
        if (by.meet !== true || Math.abs(m.y - l.y) < ((l.w + m.w) / 2) * by.side) return true;
      }
      return false;
    });
  const most = Math.max(...labels.map((l) => l.w), 0) * by.side;
  return labels.some((l, i) => {
    for (let j = i + 1; j < labels.length; j++) {
      const m = labels[j];
      if (m === undefined || m.x - l.x >= most) return false;
      if (m.x - l.x < ((l.w + m.w) / 2) * by.side && Math.abs(m.y - l.y) < line) return true;
    }
    return false;
  });
}

/** The frame, grown along the length its bars share, in which labels at the least size fit; null where none does. */
function grownFor(b: Bars, frame: Frame): Frame | null {
  for (let k = 1.05; k <= MOST; k += 0.05) {
    const g = b.up ? { ...frame, w: frame.w * k } : { ...frame, h: frame.h * k };
    if (!touch(b, g, LEAST, APART)) return g;
  }
  return null;
}

export interface LabelRoom {
  /** Hundredths of a point, as its labels are drawn. */
  readonly sz: number;
  /** The largest size, up to that, at which none prints over another; the least size where none does. */
  readonly fits: number;
  /** Where the least size does not fit either, the frame in which it does; null where none up to four times as long does. */
  readonly needs: Frame | null | undefined;
  /** Whether they print over each other as they are, by the figures alone, without the room around them. */
  readonly over: boolean;
}

/** The room for the value labels of a chart's bars; null for a chart that labels none. */
export function labelRoom(t: XmlTokens, read: ChartRead, frame: Frame): LabelRoom | null {
  const b = barsOf(t, read);
  if (b === null) return null;
  const { sz } = b.size;
  const over = touch(b, frame, sz, OVER, b.floor);
  for (let at = sz; at > LEAST; at = Math.max(LEAST, Math.ceil(at / STEP - 1) * STEP)) if (!touch(b, frame, at)) return { sz, fits: at, needs: undefined, over };
  const least = Math.min(sz, LEAST);
  return { sz, fits: least, needs: touch(b, frame, least, CLEAR) ? grownFor(b, frame) : undefined, over };
}

/** A chart part's text with its bars' value labels no larger than their bars leave room for. */
export function labelsFitted(xml: string, frame: Frame): string {
  const r = tokenizeXml(xml);
  if (!r.ok) return xml;
  const read = readChart(r.tokens);
  if (read.ex) return xml;
  const room = labelRoom(r.tokens, read, frame);
  const size = chartTextSizes(r.tokens, read).find((s) => s.part === "data labels");
  return room === null || size === undefined || room.fits >= room.sz ? xml : spliceXml(xml, size.els.flatMap((el) => textSplices(r.tokens, el, sizeSet(room.fits))));
}
