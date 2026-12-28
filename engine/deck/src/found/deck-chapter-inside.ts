// A chapter brought into a deck whose sections each start with a divider slide, left in the section of the chapter
// before it: its divider and what came with it, where nothing the section held before comes after them.
import { slidesNow, type Finding } from "@agentic-office/service/ao/check";
import { chapterOf, dividersOf, ownSection, quoted, sectionsOf, slidesOf } from "@agentic-office/service/ao/found";
import type { DeckLook } from "@agentic-office/service/ao/found";

export function chapterInside({ was, now }: DeckLook): Finding[] {
  if (was === null || now.deck.sections.length === 0) return [];
  const { deck } = now;
  const fresh = new Set(slidesNow(was, now).fresh);
  const [of, divides] = [sectionsOf(deck), dividersOf(deck, (s) => !fresh.has(s))];
  if (!divides.all) return [];
  return deck.slides.flatMap((s, i): Finding[] => {
    const section = of[i] ?? null;
    if (section === null || !fresh.has(s) || !divides.is(s) || of[i - 1] !== section) return [];
    const end = deck.slides.findIndex((x, k) => k > i && (of[k] !== section || divides.is(x)));
    const block = deck.slides.slice(i, end === -1 ? undefined : end);
    if (block.length < 2 || !block.every((x) => fresh.has(x))) return [];
    const [name, slides] = [chapterOf(deck, s), block.map((_, k) => ({ key: "chapter", slide: i + k + 1 }))];
    const fix = ownSection("them", name, slides, of);
    return [{ key: `chapter inside ${name}`, at: slidesOf(slides), seen: `they are a chapter with a divider slide of its own and stand in the section ${quoted(section)}`, fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)}`, rank: 3 }];
  });
}
