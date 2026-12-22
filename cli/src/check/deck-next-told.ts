// A slide whose notes or words lead into the slide after it, "Next we move on to the cranes", once the slides stand in
// another order and something else follows. Only where the old deck held to it: those words named the slide that came
// next there, by its title or by its section's name, and no other better. A new slide put between is not told.
import { bodyLines, every, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { titleText } from "@agentic-office/service/core";
import type { SlideModel } from "@agentic-office/service/core/pml";
import { sectionsOf } from "./deck-sections.ts";
import { leadsIn, namesOf } from "./next-words.ts";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

/** So many are named with their words, and the rest by their number. */
const NAMED = 3;

interface Told extends Spot {
  readonly notes: boolean;
  readonly says: string;
  /** The title of what follows; "" where it has none, null where nothing follows. */
  readonly follows: string | null;
}

/** The slides that a deck shows, in order, with what each is known by: its title, and its section's name where it starts one. */
interface Shown {
  readonly slides: readonly SlideModel[];
  readonly after: (s: SlideModel) => SlideModel | undefined;
  /** How well a sentence names a slide. */
  readonly named: (sentence: string, s: SlideModel) => number;
  /** Whether it names this one, and no other better. */
  readonly leads: (sentence: string, to: SlideModel) => boolean;
  /** The one slide it names better than every other. */
  readonly best: (sentence: string) => SlideModel | undefined;
}

function shownOf({ deck }: DeckRead): Shown {
  const sections = sectionsOf(deck);
  const slides = deck.slides.filter((s) => !s.hidden);
  const starts = new Map(deck.slides.flatMap((s, i) => (sections[i] != null && sections[i] !== sections[i - 1] ? [[s, sections[i]] as const] : [])));
  const named = (sentence: string, s: SlideModel): number => Math.max(namesOf(sentence, titleText(s) ?? ""), namesOf(sentence, starts.get(s) ?? ""));
  return {
    ...{ slides, named, after: (s) => slides[slides.indexOf(s) + 1] },
    leads: (sentence, to) => named(sentence, to) > 0 && slides.every((s) => named(sentence, s) <= named(sentence, to)),
    best: (sentence) => {
      const [first, second] = slides.map((s) => ({ s, much: named(sentence, s) })).sort((a, b) => b.much - a.much);
      return first !== undefined && first.much > (second?.much ?? 0) ? first.s : undefined;
    },
  };
}

const spoken = (s: SlideModel): { readonly notes: boolean; readonly says: string }[] => [
  ...leadsIn(bodyLines(s.notes?.body ?? null)).map((says) => ({ notes: true, says })),
  ...leadsIn(every(s.pieces).flatMap((p) => bodyLines(p.text))).map((says) => ({ notes: false, says })),
];

function toldIn(was: DeckRead, now: DeckRead): Told[] {
  const { to } = slidesNow(was, now);
  const [olds, news] = [shownOf(was), shownOf(now)];
  const stood = new Set(to.values());
  return olds.slides.flatMap((old): Told[] => {
    const [s, next] = [to.get(old), olds.after(old)];
    const [follows, meant] = [s === undefined ? undefined : news.after(s), next === undefined ? undefined : to.get(next)];
    if (s === undefined || s.hidden || next === undefined) return [];
    const held = new Set(spoken(old).flatMap(({ says }) => (olds.leads(says, next) ? [says] : [])));
    if (held.size === 0) return [];
    if (follows !== undefined && (follows === meant || !stood.has(follows))) return [];
    const wrong = spoken(s).find(({ says }) => (follows === undefined || news.named(says, follows) === 0) && (held.has(says) || (news.best(says) ?? s) !== s));
    return wrong === undefined ? [] : [{ ...wrong, key: `next told ${wrong.says}`, slide: now.deck.slides.indexOf(s) + 1, follows: follows === undefined ? null : (titleText(follows) ?? "").trim() }];
  });
}

const followsSaid = (f: string | null): string => (f === null ? "no slide follows it now" : f === "" ? "another slide follows it now" : `${quoted(f)} follows it now`);

export function nextTold({ was, now }: DeckLook): Finding[] {
  const all = was === null ? [] : toldIn(was, now).toSorted((a, b) => a.slide - b.slide);
  const [first] = all;
  if (first === undefined) return [];
  const one = (t: Told, who: string): string => `${who} "${t.says.replace(/[.\s]+$/u, "")}", and ${followsSaid(t.follows)}`;
  const seen =
    all.length === 1
      ? one(first, first.notes ? "its notes say" : "it says")
      : `they lead into a slide that no longer follows: ${all.slice(0, NAMED).map((t) => one(t, `${t.notes ? "the notes of slide" : "slide"} ${t.slide} ${t.notes ? "say" : "says"}`)).join("; ")}${all.length > NAMED ? `; and ${all.length - NAMED} more` : ""}`;
  return [{ key: first.key, at: slidesOf(all), seen, fix: `Let ${all.length === 1 ? "it" : "each"} lead into the slide that follows now`, rank: 2 }];
}
