// Slides that stand in none of the deck's sections, though the deck has them: a script that adds a slide leaves the list
// of the sections as it was, which names each slide it holds.
import { listed, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

interface Outside extends Spot {
  /** The section of the nearest slide before it that is in one, else of the first after it. */
  readonly section: string;
}

function outsideIn({ deck }: DeckRead): Outside[] {
  const holds = new Map(deck.sections.flatMap((x) => x.slides.map((key) => [key, x.name] as const)));
  const of = deck.slides.map((s) => holds.get(s.key) ?? null);
  const first = of.find((x) => x !== null) ?? null;
  if (first === null) return [];
  return of.flatMap((x, i) => (x === null ? [{ key: "out of sections", slide: i + 1, section: of.slice(0, i).findLast((y) => y !== null) ?? first }] : []));
}

export function outOfSections({ was, now }: DeckLook): Finding[] {
  const out = outsideIn(now);
  const [first] = out;
  if (first === undefined || (was !== null && outsideIn(was).length > 0)) return [];
  const homes = [...Map.groupBy(out, (x) => x.section)];
  const one = homes.length === 1;
  return [
    {
      ...{ key: first.key, at: slidesOf(out), rank: 3 },
      seen: `${out.length === 1 ? "it stands" : "they stand"} in none of the deck's sections`,
      fix: `Put ${listed(homes.map(([name, slides]) => `${one ? (out.length === 1 ? "it" : "them") : slidesOf(slides)} in ${quoted(name)}`))}, as the slides beside ${out.length === 1 ? "it" : "them"} are`,
    },
  ];
}
