// A text that a change left drawn as small as it had to be when its place held more, as on the slides made of a crowded
// one: PowerPoint draws a shrunk box at the scale the file stores until somebody types in it, and at its full size the
// text fits by now. LibreOffice works the scale out anew, so no page it draws shows this.
import { bodyWords, every, listed, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { slideFit } from "../deck/drawn.ts";
import { sizeOf } from "./deck-small-words.ts";
import type { DeckLook } from "./parts.ts";

/** A stored scale at most this far down is seen, in percent; PowerPoint's own steps down to it may be its other measure of the letters. */
const SEEN = 80;
/** The share of its place that the text takes at most at full size, for the same reason. */
const FILLED = 0.95;

interface Kept {
  readonly slide: number;
  readonly words: string;
  readonly scale: number;
  /** The size of most of its letters, in points, at full scale. */
  readonly size: number;
}

/** The scale a box is stored with, in percent, where its text would fit whole without; null for none. */
function keptScale(deck: DeckModel, s: SlideModel, p: PieceModel, path: readonly number[]): number | null {
  const a = p.text?.bodyPr.autofit;
  if (p.text === null || p.hidden || a?.kind !== "shrink" || a.fontScale === null || a.fontScale > SEEN) return null;
  const full = layoutBody(p.text, p.box, deck, s, { piece: path }, packMetrics(), { scale: 100, lnSpcReduction: 0 });
  return full.status === "fits" && full.needs <= p.box.h * FILLED ? a.fontScale : null;
}

const keptIn = ({ deck }: DeckRead): Kept[] =>
  deck.slides.flatMap((s, i) =>
    s.hidden || !every(s.pieces).some((p) => p.text?.bodyPr.autofit?.kind === "shrink")
      ? []
      : (slideFit(deck, i)?.all ?? []).flatMap(([p, path]): Kept[] => {
          const [scale, size, words] = [keptScale(deck, s, p, path), sizeOf(deck, s, path, p), bodyWords(p.text)];
          return scale === null || size === null || words === "" ? [] : [{ slide: i + 1, words, scale, size }];
        }),
  );

/** The texts a change left smaller than they need be, those in one scale and size together. */
export function shrunkStill({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  // A scale that the old deck stores nowhere is one a program reckoned as it saved, and no left one.
  const olds = was.deck.slides.flatMap((s) => every(s.pieces));
  const [stood, scales] = [new Set(olds.map((p) => bodyWords(p.text))), new Set(olds.flatMap((p) => (p.text?.bodyPr.autofit?.kind === "shrink" ? [p.text.bodyPr.autofit.fontScale] : [])))];
  const kept = [...scales].some((n) => n !== null && n <= SEEN) ? keptIn(now).filter((k) => !stood.has(k.words) && scales.has(k.scale)) : [];
  return [...Map.groupBy(kept, (k) => `${k.scale} ${k.size}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const slides = [...new Set(all.map((k) => k.slide))];
    const pt = Math.round((first.size * first.scale) / 10) / 10;
    return [
      {
        ...{ key: `shrunk still ${all.map((k) => k.words).join("|")}`, at: `slide${slides.length === 1 ? "" : "s"} ${listed(slides.map(String))}`, rank: 2 },
        seen: `the text is still drawn at ${Math.round(first.scale)} percent, in ${pt} pt, as when its place held more, and it fits at its full ${first.size} pt; PowerPoint keeps that scale until somebody types there`,
        fix: "Take fontScale and lnSpcReduction off its a:normAutofit",
      },
    ];
  });
}
