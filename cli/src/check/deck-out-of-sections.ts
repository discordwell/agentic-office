// Slides that stand in none of the deck's sections, though the deck has them: a script that adds a slide leaves the list
// of the sections as it was, which names each slide it holds.
import { listed, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { DeckModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

/** So many new slides may be a part of the deck of their own. */
const PART = 3;

interface Outside extends Spot {
  /** The section it was in; else that of the nearest slide before it that is in one, or of the first after it. */
  readonly section: string;
  /** Whether it was in it in the old deck. */
  readonly back: boolean;
}

/** Each slide's section by its name, null for one in none. */
function sectionsOf(deck: DeckModel): (string | null)[] {
  const holds = new Map(deck.sections.flatMap((x) => x.slides.map((key) => [key, x.name] as const)));
  return deck.slides.map((s) => holds.get(s.key) ?? null);
}

function outsideIn({ deck }: DeckRead, was: DeckRead | null): Outside[] {
  const of = sectionsOf(deck);
  const first = of.find((x) => x !== null) ?? null;
  if (first === null || !of.includes(null)) return [];
  const old = was === null ? [] : sectionsOf(was.deck);
  const [pairs, slides] = [was === null ? null : slidesNow(was.deck, deck).to, was?.deck.slides ?? []];
  const had = new Map(slides.map((s, i) => [pairs?.get(s), old[i] ?? null] as const));
  return of.flatMap((x, i) => {
    if (x !== null) return [];
    const its = had.get(deck.slides[i]) ?? null;
    return [{ key: "out of sections", slide: i + 1, section: its ?? of.slice(0, i).findLast((y) => y !== null) ?? first, back: its !== null }];
  });
}

/** "slide 2 in "Now" and slides 5 and 6 in "Next"", "them in "Now"" where all go to one. */
function into(all: readonly Outside[], alone: boolean): string {
  const homes = [...Map.groupBy(all, (x) => x.section)];
  const it = all.length === 1 ? "it" : "them";
  return listed(homes.map(([name, slides]) => `${alone && homes.length === 1 ? it : slidesOf(slides)}${slides[0]?.back === true ? " back" : ""} in ${quoted(name)}`));
}

function fixOf(out: readonly Outside[]): string {
  const { back = [], anew = [] } = Object.groupBy(out, (x) => (x.back ? "back" : "anew"));
  const alone = back.length === 0 || anew.length === 0;
  const beside = `, as the slides beside ${anew.length === 1 ? "it" : "them"} are${anew.length >= PART ? ", or in a section of their own" : ""}`;
  return `Put ${[...(back.length === 0 ? [] : [into(back, alone)]), ...(anew.length === 0 ? [] : [`${into(anew, alone)}${beside}`])].join(", and ")}`;
}

export function outOfSections({ was, now }: DeckLook): Finding[] {
  const out = outsideIn(now, was);
  const [first] = out;
  if (first === undefined || (was !== null && outsideIn(was, null).length > 0)) return [];
  const seen = `${out.length === 1 ? "it stands" : "they stand"} in none of the deck's sections`;
  return [{ key: first.key, at: slidesOf(out), seen, fix: fixOf(out), rank: 3 }];
}
