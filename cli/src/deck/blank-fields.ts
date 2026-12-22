// The places of a slide's layout that its lines leave empty, on a slide no person has seen yet: a new slide's `title:`
// or `subtitle:` with nothing after it, a place of the slide ao new gives a deck once another of it is filled, and a
// copied slide's title cleared of its words. The slide is made without such a place, since a text box is not added
// beside an empty one and an editor shows its prompt there. The slides so made with no title are said once, as a fact.
import { parseSlide, ranges, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { COMES } from "./comes.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { isEmpty } from "./placeholder-form.ts";
import { NO_TITLE } from "./titleless.ts";

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** Whether a line, of the slide's own or a new one's, names one of its layout's `places` and gives it nothing. */
export const isBlank = (p: PieceNode, places: readonly string[]): boolean =>
  places.includes(nameOf(p)) && !COMES.has(nameOf(p)) && isEmpty(p) && p.items.length === 0 && p.drawn.length === 0;

/** The places a slide can do without, which no save waits for where no line names them. */
const MAY_LACK: ReadonlySet<string> = new Set(["title", "subtitle", "kicker"]);
/** What a piece with no box is that takes a place for content. */
const TAKES: ReadonlySet<string> = new Set(["table", "chart", "picture", "pieces", "drawing"]);
/** The places for content, any of which such a piece may take. */
const isContent = (name: string): boolean => !/^(?:title|subtitle|kicker|heading|takeaway|caption|number)(?: |$)/u.test(name);

/**
 * The places of a new slide's layout that it is made without: those a line leaves empty, and its title, its subtitle
 * and its kicker where no line names them. Any other that no line names is left out too where the slide has a piece in
 * a box of its own, which stands in its stead, and else stays for a later save to fill. A table, a chart, a picture or
 * cards with no box take the first places for content that no words fill, so as many of those stay. `copies`: it gets
 * pieces in boxes that `doc` does not hold.
 */
export function leftOut(doc: SlideDoc, places: readonly string[], copies = false): string[] {
  const named = new Set(doc.pieces.map(nameOf));
  const blank = new Set(doc.pieces.filter((p) => isBlank(p, places)).map(nameOf));
  const news = doc.pieces.filter((p) => !places.includes(nameOf(p)) && !COMES.has(nameOf(p)));
  const boxed = copies || news.some((p) => p.kind === "text box" || p.box !== null);
  const takers = news.filter((p, i) => TAKES.has(p.kind ?? "") && p.box === null && !(p.kind === "pieces" && news[i - 1]?.kind === "pieces"));
  const free = places.filter((name) => !COMES.has(name) && (blank.has(name) || !named.has(name)));
  const taken = new Set(free.filter(isContent).slice(0, takers.length));
  return free.filter((name) => !taken.has(name) && (blank.has(name) || MAY_LACK.has(name) || boxed));
}

/** Whether a slide holds nothing yet: only its layout's places, each empty, as ao new's own. */
export const holdsNothing = (doc: SlideDoc, places: readonly string[]): boolean =>
  doc.pieces.some((p) => isBlank(p, places)) && doc.pieces.every((p) => isBlank(p, places) || COMES.has(nameOf(p)));

/**
 * A slide's lines without those of the places it leaves empty: every such line of a slide that held nothing, once
 * another of its places is filled or a text box is added; of a `copy`, those the slide it was copied from has words
 * in. `places`: its layout's.
 */
export function withoutBlank(was: SlideDoc, now: SlideDoc, places: readonly string[], copy: boolean): SlideDoc {
  const blank = (p: PieceNode): boolean => isBlank(p, places);
  const fills = now.pieces.some((p) => p.kind === "text box" || (places.includes(nameOf(p)) && !COMES.has(nameOf(p)) && !blank(p)));
  if (!copy && !(holdsNothing(was, places) && fills)) return now;
  const had = new Set(was.pieces.filter(blank).map((p) => p.anchor));
  const pieces = now.pieces.filter((p) => !blank(p) || (copy && p.anchor !== null && had.has(p.anchor)));
  return pieces.length === now.pieces.length ? now : { ...now, pieces };
}

/** The slides of a save no person has seen: those it or a pass before it added, and those that held nothing before it. */
export function freshSlides(base: DeckBase, now: DeckBase, before: ReadonlySet<string> = new Set()): Set<string> {
  const known = knownOf(base);
  const filled = base.slides.filter((s) => !holdsNothing(parseSlide(base.files[s.file] ?? "", known), base.layouts[s.layout] ?? []));
  const had = new Set(filled.map((s) => s.anchor));
  return new Set(now.slides.flatMap((s) => (had.has(s.anchor) && !before.has(s.anchor) ? [] : [s.anchor])));
}

/** Whether a line of a receipt is the ⚑ of one of these slides that has no title, which the deck's one line says. */
export const saysUntitled = (line: string, now: DeckBase, fresh: ReadonlySet<string>): boolean =>
  line.includes(NO_TITLE) && now.slides.some((s) => fresh.has(s.anchor) && line.startsWith(`- ${s.file} `));

/** The one line for those of these slides made with no title, in the order of the deck; none for none. */
export function untitledLine(now: Layout, fresh: ReadonlySet<string>): string[] {
  const lacks = (file: string): boolean => now.files.get(file)?.text.includes(NO_TITLE) === true;
  const at = now.base.slides.flatMap((s, i) => (fresh.has(s.anchor) && lacks(s.file) ? [i + 1] : []));
  if (at.length === 0) return [];
  const [who, them] = at.length === 1 ? [`Slide ${at[0] ?? ""} has`, "it"] : [`Slides ${ranges(at)} have`, "them"];
  return [
    `${who} no title, as written, so the outline, a list of the slides and a screen reader find none for ${them}: a line \`title: words\` under the slide's head line gives it one.`,
  ];
}
