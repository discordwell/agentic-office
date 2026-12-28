// Slides that stand in none of the deck's sections, though the deck has them: a script that adds a slide leaves the list
// of the sections as it was, which names each slide it holds. Each goes back where it was, or in the section of the
// slides beside it; a chapter that starts with a divider slide, as the deck's sections do, wants one of its own.
import { slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { chapterOf, dividersOf, ownSection, quoted, sectionsOf, slidesOf, type Spot } from "@agentic-office/service/ao/found";
import type { DeckLook } from "@agentic-office/service/ao/found";

/** So many new slides in a row may be a part of the deck of their own. */
const PART = 3;

interface Outside extends Spot {
  readonly section: string;
  /** Whether the section is to be made, for a chapter; and whether the old deck had the slide in it. */
  readonly made: boolean;
  readonly back: boolean;
}

function outsideIn(now: DeckRead, was: DeckRead | null): Outside[] {
  const { deck } = now;
  const of = sectionsOf(deck);
  const first = of.find((x) => x !== null) ?? null;
  if (first === null || !of.includes(null)) return [];
  const old = was === null ? [] : sectionsOf(was.deck);
  const had = new Map(was === null ? [] : [...slidesNow(was, now).to].map(([a, b]) => [b, old[was.deck.slides.indexOf(a)] ?? null] as const));
  const divides = dividersOf(deck).is;
  let here = { section: first, made: false };
  return deck.slides.flatMap((s, i) => {
    const [inside, before, next] = [of[i] ?? null, had.get(s) ?? null, deck.slides[i + 1]];
    if ((inside ?? before) !== null) here = { section: inside ?? before ?? "", made: false };
    else if (divides(s) && next !== undefined && of[i + 1] === null && !divides(next)) here = { section: chapterOf(deck, s), made: true };
    return inside === null ? [{ key: "out of sections", slide: i + 1, ...here, back: before !== null }] : [];
  });
}

/** What to do with the slides that go to one section. `them`: how they are called. */
function goes(slides: readonly Outside[], them: string, of: readonly (string | null)[]): string {
  const name = quoted(slides[0]?.section ?? "");
  const one = slides.length === 1;
  if (slides[0]?.made === true) return ownSection(them, slides[0].section, slides, of);
  const back = slides.filter((x) => x.back);
  if (back.length === slides.length) return `put ${them} back in ${name}`;
  if (back.length > 0) return `put ${them} in ${name}, where ${slidesOf(back)} ${back.length === 1 ? "was" : "were"}`;
  const inRow = slides.some((x, i) => slides[i + PART - 1]?.slide === x.slide + PART - 1);
  const it = one ? "it" : "them";
  // Between two sections the slide goes to the one it follows.
  const ends = slides.some((x) => (of.slice(x.slide).find((s) => s !== null) ?? x.section) !== x.section);
  const like = ends ? `the slide${one ? "" : "s"} before ${it} ${one ? "is" : "are"}` : `the slides beside ${it} are`;
  return `put ${them} in ${name}, as ${like}${inRow ? ", or in a section of their own" : ""}`;
}

export function outOfSections({ was, now }: DeckLook): Finding[] {
  const out = outsideIn(now, was);
  const [first] = out;
  if (first === undefined || (was !== null && outsideIn(was, null).length > 0)) return [];
  const groups = [...Map.groupBy(out, (x) => `${String(x.made)} ${x.section}`).values()];
  const them = (slides: readonly Outside[]): string => (groups.length > 1 ? slidesOf(slides) : out.length === 1 ? "it" : "them");
  const fix = groups.map((slides) => goes(slides, them(slides), sectionsOf(now.deck))).join("; ");
  return [{ key: first.key, at: slidesOf(out), seen: `${out.length === 1 ? "it stands" : "they stand"} in none of the deck's sections`, fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)}`, rank: 3 }];
}
