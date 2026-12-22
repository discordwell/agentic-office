// The look a new chart takes from a chart the deck holds: of its kind on the slide or the nearest slide, else of any
// kind on the nearest. It takes that chart's legend, whether a value axis shows, and what it states of its texts, axes,
// gridlines, data labels and series' colours (charts/taken-look.ts). With none in the deck, it keeps
// its own look (chart-look.ts): a few bars labelled with no value axis, a legend for more than one series. So does a
// chart of a deck of ao's own starter, whose charts are of one look as they are: a few bars take no axis from a chart of
// many.
import { paletteOf, readChart, takenLook, type ChartRead, type Palette, type TakenLook } from "../charts/index.ts";
import type { PartName } from "@agentic-office/types";
import { starterSlide } from "../pieces/under-title.ts";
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

/** What reads a part's markup: the draft's own, or the deck's this one is like. */
type Tokens = (part: PartName) => XmlTokens;

function readOf(tokens: Tokens, p: PieceModel): { read: ChartRead; t: XmlTokens; part: PartName } | null {
  const part = p.kept?.parts[0];
  if (part === undefined) return null;
  try {
    const t = tokens(part);
    return { read: readChart(t), t, part };
  } catch {
    return null;
  }
}

/**
 * The chart a new chart of `kind` on `slide` takes its look from: the deck's own, else one of the deck it was made in the
 * look of, which is on none of its slides (slide 0); null when neither holds one.
 */
export function likeChart(w: DeckWork, slide: SlideModel, kind: string): LikeChart | null {
  if (starterSlide(w.state.deck, slide)) return null;
  const slides = w.state.deck.slides;
  const palette = (part: PartName, t: XmlTokens): Palette => paletteOf(w.state.doc, part, t);
  const own = chartIn(slides, (part) => w.plan.tokens(part), slides.findIndex((s) => s.key === slide.key), kind, palette);
  if (own !== null) return own;
  const like = w.ctx.like?.() ?? null;
  const theirs = like === null ? null : chartIn(like.deck.slides, like.tokens, 0, kind);
  return theirs === null ? null : { ...theirs, slide: 0 };
}

function chartIn(
  slides: readonly SlideModel[],
  tokens: Tokens,
  at: number,
  kind: string,
  palette?: (part: PartName, t: XmlTokens) => Palette,
): LikeChart | null {
  const found = slides
    .flatMap((s, i) =>
      charts(s.pieces).flatMap((p) => {
        const r = readOf(tokens, p);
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
    look: takenLook(best.t, best.read, palette?.(best.part, best.t)),
  };
}
