// The legend and value axis a new chart takes from a chart the deck holds: of its kind on the slide or the nearest
// slide, else of any kind on the nearest. With none in the deck, it keeps its own look (chart-look.ts): a few bars
// labelled with no value axis, a legend for more than one series.
import { readChart, type ChartRead } from "../charts/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import type { DeckWork } from "./work.ts";

export interface LikeChart {
  /** c:legendPos of its legend, or null when it has none. */
  readonly legend: string | null;
  /** Its value axis is drawn. */
  readonly valueAxis: boolean;
  /** The slide it is on, from 1. */
  readonly slide: number;
}

const charts = (ps: readonly PieceModel[]): PieceModel[] =>
  ps.flatMap((p) => [...(p.kind === "chart" && !p.alternate ? [p] : []), ...charts(p.children)]);

function readOf(w: DeckWork, p: PieceModel): ChartRead | null {
  const part = p.kept?.parts[0];
  if (part === undefined) return null;
  try {
    return readChart(w.plan.tokens(part));
  } catch {
    return null;
  }
}

/** The deck's chart a new chart of `kind` on `slide` takes its legend and axis from; null when the deck holds none. */
export function likeChart(w: DeckWork, slide: SlideModel, kind: string): LikeChart | null {
  const slides = w.state.deck.slides;
  const at = slides.findIndex((s) => s.key === slide.key);
  const found = slides
    .flatMap((s, i) =>
      charts(s.pieces).flatMap((p) => {
        const read = readOf(w, p);
        return read === null || read.ex ? [] : [{ read, i }];
      }),
    )
    .map((x) => ({ ...x, same: x.read.plots.some((p) => p.words.includes(kind)) }))
    .sort((a, b) => Number(b.same) - Number(a.same) || Math.abs(a.i - at) - Math.abs(b.i - at));
  const best = found[0];
  if (best === undefined) return null;
  const value = best.read.axes.find((a) => a.kind === "value");
  return {
    legend: best.read.legend,
    valueAxis: value !== undefined && !value.deleted,
    slide: best.i + 1,
  };
}
