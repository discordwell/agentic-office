// A slide's number, date and footer: the placeholders a slide gets as a save adds it, which no line fills. A new slide
// takes those the nearest slide of its layout shows, before it first; with none, those of its layout its master turns
// on (the header's `comes`); and the footer or number the same save's deck.md line puts on the slides, before any is
// added (the engine's deck-ops/slides/add.ts and footers.ts). A new slide's line of one it gets, with the words it gets,
// asks nothing a save does not do: the slide's own line takes its place. On a slide that stands, a `slide number` or
// `footer` line adds the slide's own (placeholders.ts); a save adds no date.
import type { SlideDoc } from "@agentic-office/service/ao/deck";
import { q } from "./change.ts";
import type { DeckBase } from "./folder.ts";

/** The placeholders every new slide gets as its layout has them, which no line fills. */
export const COMES: ReadonlySet<string> = new Set(["slide number", "date", "footer"]);

type Layouts = Readonly<Record<string, readonly string[]>>;

/** The base's layouts, and the number, date and footer the new slide gets (null: the base does not say). */
export type Placing = Pick<DeckBase, "layouts" | "footers"> & {
  readonly gets: ReadonlySet<string> | null;
  /** The words a new slide's footer shows: deck.md's `footer:` as this save leaves it. */
  readonly footer: string;
  /** What deck.md says is behind a text piece with no fill of its own, which a new line's fill is told from. */
  readonly behind: string | null;
  /** The base's slides' files that hold a piece of each kind, by its name (kinds.ts). */
  readonly held?: ReadonlyMap<string, readonly string[]>;
};

/** A slide of the deck in the save's order: its layout, the number, date and footer it shows, and whether it is new. */
export interface InOrder {
  readonly layout: string | null;
  readonly shows: ReadonlySet<string> | null;
  readonly added: boolean;
}

/** The number, date and footer a slide's file shows. */
export const shownOn = (doc: SlideDoc): Set<string> =>
  new Set(doc.pieces.flatMap((p) => [p.label.split(" · ")[0] ?? ""]).filter((n) => COMES.has(n)));

/** A title slide's layout by its placeholders, whose standing slides deck.md's footer and numbers leave as they are. */
const titleLayout = (places: readonly string[]): boolean =>
  places.includes("subtitle") && !places.includes("content") && !places.includes("text");

/**
 * The number, date and footer the new slide at `i` of `order` gets on `layout`, by the base's `comes`; null where a
 * folder an older ao laid out does not say. `set` holds the footer and slide number deck.md's lines put on the slides
 * in this save.
 */
export function newSlideGets(
  order: readonly InOrder[],
  i: number,
  layout: string,
  base: Pick<DeckBase, "comes" | "footers" | "layouts">,
  set: ReadonlySet<string>,
): ReadonlySet<string> | null {
  // The slides after it that stand when it is added: the new ones after it are added later.
  const beside = [...order.slice(0, i).reverse(), ...order.slice(i + 1).filter((x) => !x.added)];
  const near = beside.find((x) => x.layout === layout);
  const put = (base.footers?.[layout] ?? []).filter((x) => set.has(x));
  if (near !== undefined)
    return near.shows === null || titleLayout(base.layouts[layout] ?? [])
      ? near.shows
      : new Set([...near.shows, ...put]);
  return base.comes === null ? null : new Set([...(base.comes[layout] ?? []), ...put]);
}

/** Why a footer line asks other words than every footer shows: deck.md's `footer:` sets them. */
export const otherFooter = (words: string): string =>
  `the footer's words are deck.md's \`footer:\` line, now ${q(words)}: change them there, and delete this line`;

/** A slide number's or date's words as a slide's own line shows them: a field, or none. */
export const FIELD: RegExp = /^(?:⟦[^⟧]+⟧)?$/u;

/** A line of a placeholder the layout has none of, with the layout's own. */
function noneOn(name: string, layout: string, layouts: Layouts): string {
  const own = layouts[layout] ?? [];
  const holds = own.length === 0 ? "which has none" : `whose placeholders are ${own.join(", ")}`;
  return `${q(name)} is no placeholder of the layout "${layout}", ${holds}`;
}

/** Where a folder an older ao laid out does not say what the new slide gets. */
const FROM_NO_LINE =
  "a new slide's number, date and footer come from the nearest slide of its layout, or with none as the deck's master turns them on, never from a line: leave this line out; once the slide is saved, its file shows those it got";

/**
 * Why a new slide's line of its number, date or footer is not written: whether the slide gets one, and why not; where
 * the base does not say, neither. Null for a line of one the slide gets that asks the words it gets: deck.md's footer,
 * or the field a slide number or date shows.
 */
export function comesWhy(name: string, layout: string, base: Placing, words: string): string | null {
  if (base.gets?.has(name) === true) {
    if (name === "footer") return words === "" || words === base.footer ? null : otherFooter(base.footer);
    return FIELD.test(words)
      ? null
      : `a new slide's ${name} shows its layout's: delete this line, and once the slide is saved write the words on its own ${name} line`;
  }
  if (base.footers !== null && !(base.footers[layout] ?? []).includes(name))
    return `${noneOn(name, layout, base.layouts)}: leave this line out`;
  if (base.gets === null) return FROM_NO_LINE;
  return `a new slide of the layout "${layout}" gets no ${name} here: it takes its number, date and footer from the nearest slide of that layout, or with none as the deck's master turns them on, and neither gives a ${name}: leave this line out`;
}

/** The placeholders of COMES a line adds to a slide that stands: a deck-wide footer or number, on this slide too. */
export const FOOT: ReadonlySet<string> = new Set(["slide number", "footer"]);

/** Why a line of a number, date or footer adds none to a slide that stands: a date never, the others in a later save. */
export const standsWhy = (name: string): string =>
  FOOT.has(name)
    ? `the slide takes a new layout in this save, which adds no ${name}: leave this line out, save, then write it again`
    : `a save adds no ${name} to a slide that stands, whatever its layout: leave this line out`;

/** Why a slide number's line with words of its own is not written: a number typed as words counts nothing. */
export const NUMBER_WORDS =
  "a slide number is a field that counts itself: write `slide number` alone on this line, or `slide numbers: on` in deck.md";

/**
 * Why the number, date or footer line of a slide whose head names a new layout that places none is not written: the
 * slide's own goes with the layout it leaves, as the save writes the new one; with none of its own, none comes. A
 * later save's line adds a footer or a number, which the new layout takes from its master where that has the place.
 */
export function relaidWhy(name: string, layout: string, layouts: Layouts, own: boolean): string {
  if (!own) return standsWhy(name);
  const later = FOOT.has(name) ? `; once this is saved, a \`${name}\` line adds one, if the slide's master has a place for it` : "";
  return `${noneOn(name, layout, layouts)}, so the slide's own goes with the layout it leaves: leave this line out${later}`;
}
