// The deck's sections listed in another order than their slides stand in: a script that moves a chapter moves its slides
// and leaves the list of the sections as it was. Silent where a section's slides do not stand together.
import { listed, type Finding } from "@agentic-office/service/ao/check";
import type { DeckModel } from "@agentic-office/service/core/pml";
import { quoted, SECTIONS, slidesOf, type Spot } from "@agentic-office/service/ao/found";
import type { DeckLook } from "@agentic-office/service/ao/found";

interface Listed {
  readonly name: string;
  readonly slides: readonly Spot[];
  readonly from: number;
  readonly to: number;
}

/** The sections that the list has in another place than their slides. */
function astray(deck: DeckModel): Listed[] {
  const at = new Map(deck.slides.map((s, i) => [s.key, i + 1] as const));
  const all = deck.sections.flatMap((x): Listed[] => {
    const slides = x.slides.flatMap((key) => at.get(key) ?? []);
    return slides.length === 0 ? [] : [{ name: x.name, slides: slides.map((slide) => ({ key: x.name, slide })), from: Math.min(...slides), to: Math.max(...slides) }];
  });
  const right = all.toSorted((a, b) => a.from - b.from);
  return right.some((x, i) => x.to > (right[i + 1]?.from ?? Infinity)) ? [] : all.filter((x, i) => x !== right[i]);
}

export function sectionsAstray({ was, now }: DeckLook): Finding[] {
  const out = astray(now.deck);
  if (out.length === 0 || (was !== null && astray(was.deck).length > 0)) return [];
  const names = listed(out.map((x) => quoted(x.name)));
  const places = listed(out.map((x) => slidesOf(x.slides)));
  return [{ key: "sections astray", at: `the sections ${names}`, seen: `the list of sections that PowerPoint shows beside the slides has them in this order, and their slides stand in another: ${places}`, fix: `Put them in the order of their slides in that list, ${SECTIONS}`, rank: 3 }];
}
