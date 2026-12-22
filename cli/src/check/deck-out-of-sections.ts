// Slides that stand in none of the deck's sections, though the deck has them: a script that adds a slide leaves the list
// of the sections as it was, which names each slide it holds. Each goes back where it was, or in the section of the
// slides beside it; a chapter that starts with a divider slide, as the deck's sections do, wants one of its own.
import type { Finding } from "@agentic-office/service/ao/check";
import { titleText } from "@agentic-office/service/core";
import type { DeckModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

/** So many new slides in a row may be a part of the deck of their own. */
const PART = 3;
/** So many sections start with a slide of one layout where it is what divides the deck. */
const DIVIDED = 2;

interface Outside extends Spot {
  readonly section: string;
  /** Whether the section is to be made, for a chapter; and whether the old deck had the slide in it. */
  readonly made: boolean;
  readonly back: boolean;
}

const NUMBER = /^\d+(?:\.\d+)*[.):]?\s+/u;
/** A slide's title less the number it starts with, which changes as chapters move. */
const nameOf = (s: SlideModel): string => (titleText(s) ?? "").replace(NUMBER, "").trim();

/** Each slide's section by its name, null for one in none. */
function sectionsOf(deck: DeckModel): (string | null)[] {
  const holds = new Map(deck.sections.flatMap((x) => x.slides.map((key) => [key, x.name] as const)));
  return deck.slides.map((s) => holds.get(s.key) ?? null);
}

/** Whether a slide is a divider: titled, in the layout that sections start with and that no slide within one has. */
function dividers(deck: DeckModel): (s: SlideModel | undefined) => boolean {
  const layouts = new Map(deck.slides.map((s) => [s.key, s.layout] as const));
  const first = deck.sections.flatMap((x) => x.slides.slice(0, 1).map((key) => layouts.get(key)));
  const within = new Set(deck.sections.flatMap((x) => x.slides.slice(1).map((key) => layouts.get(key))));
  return (s) => s !== undefined && nameOf(s) !== "" && within.size > 0 && !within.has(s.layout) && first.filter((x) => x === s.layout).length >= DIVIDED;
}

/** The old deck's sections by the titles of their slides, less a title found in two or that stands in a section still. */
function hadIn(was: DeckModel | null, now: DeckModel, of: readonly (string | null)[]): Map<string, string> {
  if (was === null) return new Map();
  const [old, still] = [sectionsOf(was), new Set(now.slides.filter((_, i) => of[i] !== null).map(nameOf))];
  const titled = Map.groupBy(was.slides.map((s, i) => ({ name: nameOf(s), section: old[i] ?? null })), (x) => x.name);
  return new Map([...titled].flatMap(([name, [first, ...more]]) => (name === "" || still.has(name) || first?.section == null || more.some((x) => x.section !== first.section) ? [] : [[name, first.section] as const])));
}

function outsideIn(deck: DeckModel, was: DeckModel | null): Outside[] {
  const of = sectionsOf(deck);
  const first = of.find((x) => x !== null) ?? null;
  if (first === null || !of.includes(null)) return [];
  const [divides, had] = [dividers(deck), hadIn(was, deck, of)];
  const numbered = deck.sections.some((x) => NUMBER.test(x.name));
  let here = { section: first, made: false };
  return deck.slides.flatMap((s, i) => {
    const [inside, before, next] = [of[i] ?? null, had.get(nameOf(s)) ?? null, deck.slides[i + 1]];
    if ((inside ?? before) !== null) here = { section: inside ?? before ?? "", made: false };
    else if (divides(s) && next !== undefined && of[i + 1] === null && !divides(next)) here = { section: numbered ? (titleText(s) ?? "") : nameOf(s), made: true };
    return inside === null ? [{ key: "out of sections", slide: i + 1, ...here, back: before !== null }] : [];
  });
}

/** Where a section to be made stands: "between "Fares" and "Crew"". */
function placeOf(of: readonly (string | null)[], slides: readonly Outside[]): string {
  const before = of.slice(0, (slides[0]?.slide ?? 1) - 1).findLast((x) => x !== null) ?? null;
  const after = of.slice(slides.at(-1)?.slide ?? 0).find((x) => x !== null) ?? null;
  if (before !== null && after !== null) return `between ${quoted(before)} and ${quoted(after)}`;
  return before === null ? `before ${quoted(after ?? "")}` : `after ${quoted(before)}`;
}

/** What to do with the slides that go to one section. `them`: how they are called. */
function goes(slides: readonly Outside[], them: string, of: readonly (string | null)[]): string {
  const name = quoted(slides[0]?.section ?? "");
  const one = slides.length === 1;
  if (slides[0]?.made === true) return `give ${them} a section of their own, ${name}, ${placeOf(of, slides)}, as the other chapters have that start with such a slide`;
  const back = slides.filter((x) => x.back);
  if (back.length === slides.length) return `put ${them} back in ${name}`;
  if (back.length > 0) return `put ${them} in ${name}, where ${slidesOf(back)} ${back.length === 1 ? "was" : "were"}`;
  const inRow = slides.some((x, i) => slides[i + PART - 1]?.slide === x.slide + PART - 1);
  return `put ${them} in ${name}, as the slides beside ${one ? "it" : "them"} are${inRow ? ", or in a section of their own" : ""}`;
}

export function outOfSections({ was, now }: DeckLook): Finding[] {
  const out = outsideIn(now.deck, was?.deck ?? null);
  const [first] = out;
  if (first === undefined || (was !== null && outsideIn(was.deck, null).length > 0)) return [];
  const groups = [...Map.groupBy(out, (x) => `${String(x.made)} ${x.section}`).values()];
  const them = (slides: readonly Outside[]): string => (groups.length > 1 ? slidesOf(slides) : out.length === 1 ? "it" : "them");
  const fix = groups.map((slides) => goes(slides, them(slides), sectionsOf(now.deck))).join("; ");
  return [{ key: first.key, at: slidesOf(out), seen: `${out.length === 1 ? "it stands" : "they stand"} in none of the deck's sections`, fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)}`, rank: 3 }];
}
