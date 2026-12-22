// Words that run out at the sides of the filled or outlined shape they stand in, as they are set not to wrap: they are
// drawn half on it and half beside it.
import { bodyWords, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { packagePart } from "@agentic-office/service/core";
import { comeByClicks, type PieceModel } from "@agentic-office/service/core/pml";
import { slideFit } from "../deck/drawn.ts";
import { TILTED } from "./deck-words-crossed.ts";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

/** Out by less than this, 0.1 in in all, shows in no slide. */
const SEEN = 91_440;

interface Out extends Spot {
  readonly words: string;
  /** The width the shape needs for them, in EMU, with its insets. */
  readonly needs: number;
}

const OUTLINE = /<\/a:(?:prstGeom|custGeom)>[\s\S]*?<a:ln\b[^>]*>\s*<a:solidFill\b/u;
const isShown = (p: PieceModel, xml: string): boolean => (p.fill !== "none" && p.fill !== "inherited") || OUTLINE.test(xml.replace(/<p:txBody[\s\S]*$/u, "")) || (p.fill === "inherited" && (p.style?.fill ?? null) !== null);

function outIn({ doc, deck }: DeckRead): Out[] {
  return deck.slides.flatMap((s, i): Out[] => {
    const xml = packagePart(doc, s.part)?.xml?.text ?? "";
    if (s.hidden || !xml.includes('wrap="none"')) return [];
    const all = comeByClicks(doc, s) ? [] : (slideFit(deck, i)?.all ?? []);
    return all.flatMap(([p, , e]) => {
      if (e === undefined || p.kind !== "shape" || p.rotation !== 0 || e.turned || p.text?.bodyPr.wrap !== "none" || (p.text.bodyPr.vert ?? "horz") !== "horz" || p.text.bodyPr.autofit?.kind === "grow") return [];
      const widest = Math.max(0, ...e.words.map((l) => l.w));
      const own = xml.slice(p.src.from, p.src.to);
      if (widest <= e.box.w + SEEN || TILTED.test(own) || !isShown(p, own)) return [];
      const words = bodyWords(p.text);
      return [{ slide: i + 1, key: `beside ${words}`, words, needs: widest + 2 * SEEN }];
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
  return [
    {
      ...{ key: first.key, at: slidesOf(anew), rank: 1 },
      seen: `the words ${some(words)} run out at the sides of the ${one ? "shape" : "shapes"} they stand in`,
      fix: `Let them wrap in ${one ? "it" : "them"}, or make ${one ? `it ${(Math.ceil((first.needs / 914_400) * 10) / 10).toFixed(1)} in wide` : "each as wide as its words"}`,
    },
  ];
}
