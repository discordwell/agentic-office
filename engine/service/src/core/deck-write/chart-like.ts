// The look a new chart takes from a chart the deck holds: of its kind on the slide or the nearest slide, else of any
// kind on the nearest. It takes that chart's legend, whether a value axis shows, its title's size, weight, colour and
// face, its gridlines, tick marks, axis lines and data labels (charts/taken-look.ts). With none in the deck, it keeps
// its own look (chart-look.ts): a few bars labelled with no value axis, a legend for more than one series.
import { readChart, takenLook, type ChartRead, type TakenLook } from "../charts/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { DeckWork } from "./work.ts";

export interface LikeChart {
  /** c:legendPos of its legend, or null when it has none. */
  readonly legend: string | null;
  /** Its value axis is drawn. */
  readonly valueAxis: boolean;
  /** The slide it is on, from 1. */
  readonly slide: number;
  readonly look: TakenLook;
}

const charts = (ps: readonly PieceModel[]): PieceModel[] =>
  ps.flatMap((p) => [...(p.kind === "chart" && !p.alternate ? [p] : []), ...charts(p.children)]);

function readOf(w: DeckWork, p: PieceModel): { read: ChartRead; t: XmlTokens } | null {
  const part = p.kept?.parts[0];
  if (part === undefined) return null;
  try {
    const t = w.plan.tokens(part);
    return { read: readChart(t), t };
  } catch {
    return null;
  }
}

/** The deck's chart a new chart of `kind` on `slide` takes its look from; null when the deck holds none. */
export function likeChart(w: DeckWork, slide: SlideModel, kind: string): LikeChart | null {
  const slides = w.state.deck.slides;
  const at = slides.findIndex((s) => s.key === slide.key);
  const found = slides
    .flatMap((s, i) =>
      charts(s.pieces).flatMap((p) => {
        const r = readOf(w, p);
        return r === null || r.read.ex ? [] : [{ ...r, i }];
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
    look: takenLook(best.t, best.read),
  };
}
