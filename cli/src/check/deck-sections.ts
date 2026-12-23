// What the finders of a deck's sections share: the section each slide stands in, and which slides start a chapter.
import { TITLE_NUMBER } from "@agentic-office/service/ao/check";
import { titleText } from "@agentic-office/service/core";
import type { DeckModel, SlideModel } from "@agentic-office/service/core/pml";
import { quoted, type Spot } from "./said-once.ts";

/** So many sections start with a slide of one layout where it is what divides the deck. */
const DIVIDED = 2;

/** Each slide's section by its name, null for one in none. */
export function sectionsOf(deck: DeckModel): (string | null)[] {
  const holds = new Map(deck.sections.flatMap((x) => x.slides.map((key) => [key, x.name] as const)));
  return deck.slides.map((s) => holds.get(s.key) ?? null);
}

export interface Dividers {
  /** Whether a slide is one: titled, in the layout that sections start with and that no slide within one has. */
  readonly is: (s: SlideModel | undefined) => boolean;
  /** Whether each section starts with one, the first aside, which may start with the deck's cover. */
  readonly all: boolean;
}

/** The slides that divide a deck, by those of its slides that `counts`. */
export function dividersOf(deck: DeckModel, counts: (s: SlideModel) => boolean = () => true): Dividers {
  const by = new Map(deck.slides.filter(counts).map((s) => [s.key, s.layout] as const));
  const sections = deck.sections.map((x) => x.slides.flatMap((key) => by.get(key) ?? [])).filter((x) => x.length > 0);
  const within = new Set(sections.flatMap((x) => x.slice(1)));
  const starts = Map.groupBy(sections.flatMap((x) => x.slice(0, 1)), (layout) => layout);
  const divides = (layout: SlideModel["layout"] | undefined): boolean => layout !== undefined && within.size > 0 && !within.has(layout) && (starts.get(layout)?.length ?? 0) >= DIVIDED;
  return { is: (s) => s !== undefined && (titleText(s) ?? "").trim() !== "" && divides(s.layout), all: sections.slice(1).every(([first]) => divides(first)) };
}

/** What the section of the chapter that `s` starts is called: its title, less its number where no section's name has one. */
export function chapterOf(deck: DeckModel, s: SlideModel): string {
  const title = (titleText(s) ?? "").trim();
  return deck.sections.some((x) => TITLE_NUMBER.test(x.name)) ? title : title.replace(TITLE_NUMBER, "");
}

/** Where a deck lists its sections, each with its slides. */
export const SECTIONS = "<p14:sectionLst> in ppt/presentation.xml";

/** What to do with the slides of a chapter in no section of its own. `them`: how they are called; `of`: each slide's section. */
export function ownSection(them: string, name: string, slides: readonly Spot[], of: readonly (string | null)[]): string {
  const before = of.slice(0, (slides[0]?.slide ?? 1) - 1).findLast((x) => x !== null) ?? null;
  const after = of.slice(slides.at(-1)?.slide ?? 0).find((x) => x !== null && x !== before) ?? null;
  const [a, b] = [quoted(before ?? ""), quoted(after ?? "")];
  const place = before !== null && after !== null ? `between ${a} and ${b}` : before === null ? `before ${b}` : `after ${a}`;
  return `give ${them} a section of their own, ${quoted(name)}, ${place} in the list of sections, ${SECTIONS}, as the deck's other chapters have`;
}
