// Words that run out at the sides of the filled or outlined shape they stand in, as they are set not to wrap: they are
// drawn half on it and half beside it.
import { bodyWords, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { packagePart } from "@agentic-office/service/core";
import { comeByClicks, type PieceModel } from "@agentic-office/service/core/pml";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import type { Box, Emu } from "@agentic-office/types";
import { sizedRuns } from "@agentic-office/service/core/pieces";
import { slideFit, type Placed, type SlideFit } from "../deck/drawn.ts";
import { roomFor } from "./deck-lands.ts";
import { TILTED } from "./deck-words-crossed.ts";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";
import { upper } from "./say.ts";

/** Out by less than this, 0.1 in in all, shows in no slide. */
const SEEN = 91_440;

interface Out extends Spot {
  readonly words: string;
  /** What holds them, as it is said of one shape. */
  readonly ways: readonly string[];
}

const EMU = 914_400;
/** A smaller text than this, in points, is no way to hold words on one line. */
const SMALLEST = 12;
/** The ways named at the most. */
const WAYS = 2;

/** The pieces with the words of the one at `path` let wrap. */
const wrapping = (ps: readonly PieceModel[], [at, ...in_]: readonly number[]): PieceModel[] =>
  ps.map((p, k) => {
    if (k !== at) return p;
    if (in_.length > 0) return { ...p, children: wrapping(p.children, in_) };
    return p.text === null ? p : { ...p, text: { ...p.text, bodyPr: { ...p.text.bodyPr, wrap: "square" } } };
  });

/**
 * What holds the words of a shape that runs out of it by its sides: to let them wrap, where they fit its height; the
 * width they need, where nothing stands there; to let them wrap in a taller one; or the size at which they fit on
 * their line.
 */
function waysIn(deck: DeckRead["deck"], fit: SlideFit, [p, path, e]: Placed): string[] {
  if (e === undefined || p.text === null) return [];
  const widest = Math.max(0, ...e.words.map((l) => l.w)) + 2 * SEEN;
  const has = roomFor(deck.size, fit, path);
  const wrapped = layoutBody(p.text, p.box, deck, { ...fit.slide, pieces: wrapping(fit.slide.pieces, path) }, { piece: path }, packMetrics());
  const [wide, high] = [Math.ceil((widest / EMU) * 10) / 10, Math.ceil((wrapped.needs / EMU) * 20 + 0.5) / 20];
  const [size = 0, ...others] = new Set(sizedRuns(deck, fit.slide, { piece: path }, p.text).map((r) => r.pt));
  const one = others.length > 0 ? 0 : Math.floor((size * (e.box.w - 2 * SEEN)) / (widest - 2 * SEEN));
  const fits = wrapped.status !== "not_computed" && wrapped.needs <= p.box.h;
  return [
    ...(fits ? ["let them wrap in it"] : []),
    ...(has(p.box, { ...p.box, w: Math.round(wide * EMU) as Emu }) ? [`make it ${wide.toFixed(1)} in wide`] : []),
    ...(!fits && wrapped.status !== "not_computed" && has(p.box, { ...p.box, h: Math.round(high * EMU) as Emu } satisfies Box) ? [`let them wrap in it and make it ${high.toFixed(2)} in high`] : []),
    ...(one >= SMALLEST ? [`set them at ${one} pt`] : []),
  ].slice(0, WAYS);
}

const OUTLINE = /<\/a:(?:prstGeom|custGeom)>[\s\S]*?<a:ln\b[^>]*>\s*<a:solidFill\b/u;
const isShown = (p: PieceModel, xml: string): boolean => (p.fill !== "none" && p.fill !== "inherited") || OUTLINE.test(xml.replace(/<p:txBody[\s\S]*$/u, "")) || (p.fill === "inherited" && (p.style?.fill ?? null) !== null);

function outIn({ doc, deck }: DeckRead): Out[] {
  return deck.slides.flatMap((s, i): Out[] => {
    const xml = packagePart(doc, s.part)?.xml?.text ?? "";
    if (s.hidden || !xml.includes('wrap="none"')) return [];
    const fit = comeByClicks(doc, s) ? null : slideFit(deck, i);
    return (fit?.all ?? []).flatMap((placed) => {
      const [p, , e] = placed;
      if (e === undefined || p.kind !== "shape" || p.rotation !== 0 || e.turned || p.text?.bodyPr.wrap !== "none" || (p.text.bodyPr.vert ?? "horz") !== "horz" || p.text.bodyPr.autofit?.kind === "grow") return [];
      const widest = Math.max(0, ...e.words.map((l) => l.w));
      const own = xml.slice(p.src.from, p.src.to);
      if (widest <= e.box.w + SEEN || TILTED.test(own) || !isShown(p, own)) return [];
      const words = bodyWords(p.text);
      return [{ slide: i + 1, key: `beside ${words}`, words, ways: fit === null ? [] : waysIn(deck, fit, placed) }];
    });
  });
}

export function wordsBeside({ was, now }: DeckLook): Finding[] {
  const found = outIn(now);
  const had = new Set(was === null || found.length === 0 ? [] : outIn(was).map((x) => x.key));
  const anew = found.filter((x) => !had.has(x.key));
  const [first] = anew;
  if (first === undefined) return [];
  const words = [...new Set(anew.map((x) => quoted(x.words)))];
  const one = words.length === 1;
  const said = one ? first.ways.join(", or ") : "make each as wide as its words, or let them wrap where the shape is high enough";
  return [
    {
      ...{ key: first.key, at: slidesOf(anew), rank: 1 },
      seen: `the words ${some(words)} run out at the sides of the ${one ? "shape" : "shapes"} they stand in`,
      fix: said === "" ? "Give them a shape that holds them, or a smaller size" : upper(said),
    },
  ];
}
