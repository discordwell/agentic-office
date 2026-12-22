// The words of a chart that are hard to read on what the chart stands on, as dark axis names and values on a dark panel
// or slide: its title, axes, legend and the labels beside its marks, judged on the fill of the chart's own area, else on
// what the slide draws behind it. A chart that stands on more than one colour, on a picture or on a gradient is judged on
// nothing, and so are labels inside bars and slices. A chart whose area states no fill may be drawn on none or on the
// theme's background, by the application, so its words are named only where they are hard to read on both.
import type { Box, Emu } from "@agentic-office/types";
import type { PieceView } from "@agentic-office/contracts";
import { chartWords } from "@agentic-office/service/ao/deck";
import { contrast } from "@agentic-office/service/core/checks";
import { drawColor, type ColorContext, type PieceModel } from "@agentic-office/service/core/pml";
import { inkOver, paintIn, showing, type BehindCtx } from "./behind.ts";
import type { SlideFit } from "./drawn.ts";
import { LEAST, type Faint } from "./faint.ts";

/** How far in from a chart's edges its words may stand, as a share of its width and height. */
const EDGE = 0.06;

/** The middle of a chart's box, and a point in from each corner: all on one colour, or it stands on several. */
function pointsOf(b: Box): Box[] {
  const at = (x: number, y: number): Box => ({ x: Math.round(b.x + b.w * x) as Emu, y: Math.round(b.y + b.h * y) as Emu, w: 0 as Emu, h: 0 as Emu });
  return [at(0.5, 0.5), at(EDGE, EDGE), at(1 - EDGE, EDGE), at(EDGE, 1 - EDGE), at(1 - EDGE, 1 - EDGE)];
}

interface FaintWords {
  readonly part: string;
  readonly rgb: string;
  readonly on: string;
  readonly size: Faint["size"];
}

/** The words of the chart at `at` of a slide's pieces that are hard to read on its ground. */
export function chartFaints(c: BehindCtx, sf: SlideFit, colors: ColorContext, at: number): FaintWords[] {
  const [p, , extent] = sf.all[at] ?? [];
  const words = p?.kind === "chart" ? chartWords(c.doc, p) : null;
  if (p === undefined || words === null) return [];
  const { fill, texts } = words;
  if (typeof fill === "string" && fill !== "none" && fill !== "inherited") return [];
  const own = { ...colors, map: words.map ?? colors.map };
  const area = typeof fill === "string" ? null : fill;
  const paint = paintIn(c, sf, own);
  const [first, ...rest] = pointsOf(extent?.box ?? p.box).map((b) => paint(at, b, area));
  const on = first?.from === null ? first.rgb : null;
  if (on === null || rest.some((x) => x.rgb !== on || x.from !== null)) return [];
  const auto = fill === "inherited" ? drawColor({ slot: "bg1", mods: [] }, own).rgb : on;
  return texts.flatMap(({ part, sz, bold, colour }) => {
    const ink = colour ?? { slot: "tx1" as const, mods: [] };
    const rgb = inkOver(drawColor(ink, own).rgb, ink, on);
    const size = sz >= (bold ? 1400 : 1800) ? "large" : "small";
    return Math.max(contrast(rgb, on), contrast(rgb, auto)) < LEAST[size] ? [{ part, rgb, on, size }] : [];
  });
}

/** Slide `slide`'s charts with words hard to read, each once a look, with the line that mends all of its words. */
export function faintCharts(
  c: BehindCtx,
  slide: number,
  sf: SlideFit,
  colors: ColorContext,
  viewOf: (m: PieceModel) => PieceView | undefined,
): Faint[] {
  return sf.all.flatMap(([p], at) => {
    const v = viewOf(p);
    const faint = v === undefined ? [] : chartFaints(c, sf, colors, at);
    const worst = [...faint].sort((a, b) => contrast(a.rgb, a.on) - contrast(b.rgb, b.on))[0];
    if (v === undefined || worst === undefined) return [];
    const [ratio, best] = [contrast(worst.rgb, worst.on), showing(worst.on, colors)];
    const parts = [...new Set(faint.map((f) => f.part))].join(", ");
    const flag =
      best.ratio >= LEAST[worst.size]
        ? `⚑ the words of its ${parts} are hard to read, at ${ratio.toFixed(1)} to 1 against what is behind them where ${LEAST[worst.size]} to 1 is the least: write a line \`text colour: ${best.slot}\` under it`
        : null;
    const looks = new Map(faint.map((f) => [`${f.rgb} ${f.size}`, f] as const));
    return [...looks.values()].map((f) => ({
      anchor: v.anchor,
      slide,
      look: `chart words ${f.rgb} on ${f.on}`,
      ratio: contrast(f.rgb, f.on),
      size: f.size,
      flag,
    }));
  });
}
