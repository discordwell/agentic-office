// A slide's number, date and footer: the placeholders a slide gets as a save adds it, which no line fills. A new slide
// takes those the nearest slide of its layout shows, before it first; with none, those of its layout its master turns
// on (the header's `comes`); and the footer or number the same save's deck.md line puts on the slides, before any is
// added (the engine's deck-ops/slides/add.ts and footers.ts). A new slide's line of one it gets, with the words it gets,
// asks nothing a save does not do: the slide's own line takes its place. A date line of other words is written, as the
// date is typed on each slide, and so is a footer line of deck.md's words where the slide would get another slide's own.
// One the slide does not get, on a layout that places it, is made on the slide once it is added. On a slide that stands,
// a `slide number` or `footer` line adds the slide's own (placeholders.ts); a save adds no date.
import { plainOf, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { blockLines } from "./blocks.ts";
import { change, q, type Change } from "./change.ts";
import type { DeckBase, SlideBase } from "./folder.ts";
import type { ShapeLooks } from "./shape-looks.ts";

/** The placeholders every new slide gets as its layout has them, which no line fills. */
export const COMES: ReadonlySet<string> = new Set(["slide number", "date", "footer"]);

type Layouts = Readonly<Record<string, readonly string[]>>;

/** The number, date and footer a slide shows, each with its words. */
export type Shown = ReadonlyMap<string, string>;

/** The base's layouts, and the number, date and footer the new slide gets (null: the base does not say). */
export type Placing = Pick<DeckBase, "layouts" | "footers" | "grounds"> & {
  readonly gets: Shown | null;
  /** The layouts that draw none of their master's pieces. */
  readonly hiding: readonly string[];
  /** The footer's words in deck.md, as this save leaves them; a new slide may get another slide's own. */
  readonly footer: string;
  /** What deck.md says is behind a text piece with no fill of its own, which a new line's fill is told from. */
  readonly behind: string | null;
  /** Whether the deck holds a picture of this name (ground.ts). */
  readonly media: (name: string) => boolean;
  /** The base's slides' files that hold a piece of each kind, by its name (kinds.ts). */
  readonly held?: ReadonlyMap<string, readonly string[]>;
  /** The deck's own looks of its shapes, which a new one takes (shape-looks.ts). */
  readonly looks?: ShapeLooks;
  /** The save's next pass puts copies of other slides' pieces on the slide, each in a box of its own. */
  readonly copies?: boolean;
};

/** A slide of the deck in the save's order: its layout, the number, date and footer it shows, and whether it is new. */
export interface InOrder {
  readonly layout: string | null;
  readonly shows: Shown | null;
  readonly added: boolean;
}

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";
/** Whether a piece is a slide's number, date or footer. */
export const isFoot = (p: PieceNode): boolean => COMES.has(nameOf(p));
/** A piece's words as its line and those under it show them. */
export const wordsOf = (p: PieceNode): string => p.text ?? p.paras.map((x) => x.text).join("\n");

/**
 * The number, date and footer a slide's file shows as this save leaves them: in the words its lines have `now`, none
 * where its line is deleted; a footer of one paragraph whose line stays as it was takes `footer`, the words deck.md's
 * line sets in this save (null for none).
 */
export function shownOn(doc: SlideDoc, now: SlideDoc, footer: string | null): Shown {
  const shows = new Map<string, string>();
  for (const p of doc.pieces.filter((x) => COMES.has(nameOf(x)))) {
    const is = now.pieces.find((x) => x.anchor === p.anchor);
    if (is === undefined) continue;
    const set = nameOf(p) === "footer" && p.paras.length < 2 && wordsOf(is) === wordsOf(p) ? footer : null;
    shows.set(nameOf(p), set ?? wordsOf(is));
  }
  return shows;
}

/** What a new slide shows of `gets` once its own lines' words, in the `fill` of its add, are written. */
export const shownWith = (gets: Shown | null, fill: Readonly<Record<string, unknown>>): Shown | null =>
  gets === null
    ? null
    : new Map([...gets].map(([n, its]) => [n, typeof fill[n] === "string" ? fill[n] : its] as const));

/**
 * The deck's slides as the save's adds find them, and where each of `now` stands among them: in the save's order, with
 * the slides it deletes still there, each before the slide it stood before and after any new one there, since a save
 * adds before it deletes.
 */
export function asAdded<S extends Pick<SlideBase, "anchor">, N extends { readonly slide: S | null }>(
  slides: readonly S[],
  now: readonly N[],
  deleted: ReadonlySet<string>,
  stands: (s: S, x?: N) => InOrder,
): { readonly order: InOrder[]; readonly at: readonly number[] } {
  const goneBefore = (i: number): InOrder[] => {
    const run = slides.slice(0, i);
    return run.slice(run.findLastIndex((s) => !deleted.has(s.anchor)) + 1).map((s) => stands(s));
  };
  const order: InOrder[] = [];
  const at = now.map((x) => {
    if (x.slide === null) return order.push({ layout: null, shows: null, added: true }) - 1;
    return order.push(...goneBefore(slides.indexOf(x.slide)), stands(x.slide, x)) - 1;
  });
  order.push(...goneBefore(slides.length));
  return { order, at };
}

/** A title slide's layout by its placeholders, whose standing slides deck.md's footer and numbers leave as they are. */
const titleLayout = (places: readonly string[]): boolean =>
  places.includes("subtitle") && !places.includes("content") && !places.includes("text");

/** Placeholders no slide shows yet, with no words, or a footer with those this save sets. */
const made = (names: readonly string[], footer = ""): [string, string][] =>
  names.map((n) => [n, n === "footer" ? footer : ""]);

/**
 * The number, date and footer the new slide at `i` of `order` gets on `layout`, by the base's `comes`; null where a
 * folder an older ao laid out does not say. `set` holds the footer and slide number deck.md's lines put on the slides
 * in this save, the footer in the words `footer`.
 */
export function newSlideGets(
  order: readonly InOrder[],
  i: number,
  layout: string,
  base: Pick<DeckBase, "comes" | "footers" | "layouts">,
  set: ReadonlySet<string>,
  footer: string,
): Shown | null {
  // The slides after it that stand when it is added: the new ones after it are added later.
  const beside = [...order.slice(0, i).reverse(), ...order.slice(i + 1).filter((x) => !x.added)];
  const near = beside.find((x) => x.layout === layout);
  const put = (base.footers?.[layout] ?? []).filter((x) => set.has(x));
  if (near !== undefined)
    return near.shows === null || titleLayout(base.layouts[layout] ?? [])
      ? near.shows
      : new Map([...made(put, footer), ...near.shows]);
  return base.comes === null ? null : new Map([...made(base.comes[layout] ?? []), ...made(put, footer)]);
}

/** Why a footer line asks other words than every footer shows: deck.md's `footer:` sets them. */
export const otherFooter = (words: string): string =>
  `the footer's words are deck.md's \`footer:\` line, now ${q(words)}: change them there, and delete this line`;

/** Why a new slide's footer line of other words is not written, where the slide gets another slide's own footer. */
const neitherFooter = (its: string, deck: string): string =>
  `a new slide's footer is the nearest slide's, here ${q(its)}, or the words of deck.md's \`footer:\` line, ${q(deck)}: write one of these on this line, or leave it out; once the slide is saved, its own footer line takes other words`;

/** A slide number's or date's words as a slide's own line shows them: a field, or none. */
export const FIELD: RegExp = /^(?:⟦[^⟧]+⟧)?$/u;

/** A line of a placeholder the layout has none of, with the layout's own. */
function noneOn(name: string, layout: string, layouts: Layouts): string {
  const own = layouts[layout] ?? [];
  const holds = own.length === 0 ? "which has none" : `whose placeholders are ${own.join(", ")}`;
  return `${q(name)} is no placeholder of the layout "${layout}", ${holds}`;
}

/** A date line of words where the deck's slides show the day by a field. */
const dateField = (its: string): string =>
  `this deck's slides show the day by a field that sets itself: write \`date: ${its}\`, or leave this line out, and the new slide shows it too`;

/** Where a folder an older ao laid out does not say what the new slide gets. */
const FROM_NO_LINE =
  "a new slide's number, date and footer come from the nearest slide of its layout, or with none as the deck's master turns them on, never from a line: leave this line out; once the slide is saved, its file shows those it got";

/**
 * What a new slide's line of its number, date or footer asks: what comes with it, other words in it, one of its own that
 * none comes for, or why none of these.
 */
export type Asked = "comes" | "own" | { readonly words: string } | { readonly why: string };

/**
 * What a new slide's line of its number, date or footer asks. One the slide gets, in the words it gets (a copied
 * slide line's, a field) or none, comes with it; a date typed on the slides is written in the line's own words, a
 * field's stays the field; a footer in deck.md's words is written where the slide gets other words, or words the base
 * does not say. One it does not get is its own, where its layout places one and the line has its words or needs none.
 * Else why it is not written; where the base does not say what a new slide gets, neither.
 */
export function comesAsked(name: string, layout: string, base: Placing, words: string): Asked {
  const its = base.gets?.get(name);
  if (its !== undefined) {
    if (words === "" || words === its || (name !== "footer" && FIELD.test(words))) return "comes";
    if (name === "footer") {
      if (words === base.footer) return { words };
      return { why: its === "" || its === base.footer ? otherFooter(base.footer) : neitherFooter(its, base.footer) };
    }
    if (name === "slide number") return { why: NUMBER_WORDS };
    return FIELD.test(its) && its !== "" ? { why: dateField(its) } : { words };
  }
  if (base.footers !== null && !(base.footers[layout] ?? []).includes(name))
    return { why: `${noneOn(name, layout, base.layouts)}: leave this line out` };
  if (base.gets === null) return { why: FROM_NO_LINE };
  if (name === "slide number") return FIELD.test(words) ? "own" : { why: NUMBER_WORDS };
  if (!FIELD.test(words) || (name === "footer" && base.footer !== "")) return "own";
  const line = name === "date" ? "date: 4 May 2034" : "footer: words";
  return {
    why: `a new slide of the layout "${layout}" gets no ${name} here, so its line needs the words it shows: write \`${line}\`, or leave this line out`,
  };
}

/** The slide a line's number, date or footer is made on: its file, its anchor and title, and the deck's footer words. */
export interface FootCtx {
  readonly file: string;
  readonly slide: string;
  readonly title: string | null;
  readonly footer: string;
}

/**
 * A slide's own number, date or footer from its line: the deck's footer words where the line writes none. `after`: a new
 * slide's file, whose add goes first.
 */
export function footMade(c: FootCtx, p: PieceNode, after: string | null = null): Change {
  const name = nameOf(p);
  const own = FIELD.test(p.text ?? "") ? "" : (p.text ?? "");
  const words = name === "slide number" ? "" : name === "footer" && own === "" ? c.footer : own;
  const said = words === "" ? "the slide's number, a field that counts itself" : q(words);
  return change(
    { file: c.file, line: p.line, lines: blockLines([p]) },
    `${name} added: ${said}, in its layout's place and look`,
    "deck.slides",
    {
      placeholder: c.slide,
      expect: c.title ?? "untitled",
      fill: { [name]: words === "" ? [] : [plainOf(words)] },
    },
    [c.slide],
    c.slide,
    after,
  );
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
