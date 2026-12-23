// A new slide without the slide number, the footer or the date that the deck's other slides show, as a script leaves one
// that it adds from a layout: python-pptx makes the places for its title and its text and none for its foot. Said once
// for all such slides, with the slide to copy the places from. Silent for a title, a section or a closing slide, one
// that a picture covers, and one whose layout has no such place.
import { bodyWords, every, listed, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { isTitleLayout } from "@agentic-office/service/core/pieces";
import { layoutOf, type DeckModel, type SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { slidesOf } from "./said-once.ts";

/** The places of a slide's foot, as a person calls them and as python-pptx does. */
const FEET = [
  { type: "sldNum", word: "slide number", python: "SLIDE_NUMBER" },
  { type: "ftr", word: "footer", python: "FOOTER" },
  { type: "dt", word: "date", python: "DATE" },
] as const;
type Foot = (typeof FEET)[number];

/** Other slides that show it, from which on it is the deck's way. */
const OTHERS = 3;
/** A last slide closes the deck with fewer words than this under its title, or under a title of a word or two with fewer than twice as many. */
const CLOSING = 6;
const TITLE_WORDS = 3;
/** The share of the slide from which on a picture is its ground. */
const COVERS = 0.8;
const APART = /\b(?:title slide|cover|section|divider|chapter|agenda|clos(?:e|ing)|end|thanks?|thank you|questions?|q ?& ?a|contact)\b/iu;
const LAID: ReadonlySet<string> = new Set(["title", "ctrTitle", "sldNum", "ftr", "dt"]);

/** Whether a slide shows such a thing, in its place or in a box of its own. */
function shows(s: SlideModel, { type }: Foot): boolean {
  const field = type === "sldNum" ? "slidenum" : "datetime";
  return every(s.pieces).some((p) => {
    if (p.hidden) return false;
    const holds = p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "field" && r.type.startsWith(field))) === true;
    return p.placeholder?.type === type ? holds || bodyWords(p.text) !== "" : type !== "ftr" && holds;
  });
}

const wordsIn = (text: string): number => text.split(" ").filter((w) => w !== "").length;

/** A slide of the deck's body: its number, its footer and its date are asked for. */
function isBody(deck: DeckModel, s: SlideModel): boolean {
  const layout = layoutOf(deck, s);
  if (layout === null || s.hidden || isTitleLayout(layout) || layout.type === "secHead" || APART.test(layout.name)) return false;
  const pieces = every(s.pieces).filter((p) => !p.hidden);
  const own = pieces.filter((p) => !LAID.has(p.placeholder?.type ?? ""));
  const words = own.reduce((n, p) => n + wordsIn(bodyWords(p.text)), 0);
  const drawn = own.some((p) => p.table !== null || ["picture", "chart", "smartart", "media", "ole"].includes(p.kind));
  const title = bodyWords(pieces.find((p) => p.placeholder?.type === "title")?.text ?? null);
  const isCovered = own.some((p) => p.kind === "picture" && p.box.w * p.box.h >= COVERS * deck.size.cx * deck.size.cy);
  const closes = deck.slides.at(-1) === s && !drawn && (words < (wordsIn(title) < TITLE_WORDS ? 2 * CLOSING : CLOSING) || APART.test(title));
  return (words > 0 || drawn) && !isCovered && !closes;
}

/** The places of the kind that a slide or its layout keeps, by their numbers. */
const placesIn = (places: readonly { readonly type: string; readonly idx: number }[], { type }: Foot): number[] => places.flatMap((p) => (p.type === type ? [p.idx] : []));
const placesOn = (s: SlideModel, foot: Foot): number[] => placesIn(every(s.pieces).flatMap((p) => p.placeholder ?? []), foot);

interface Bare {
  readonly slide: SlideModel;
  readonly lacks: readonly Foot[];
  /** The slides whose places fit its layout, those of its own layout and the nearest first. */
  readonly from: readonly SlideModel[];
}

/** The new slides that lack what the deck's own show, and showed. `kept`: each slide of the old deck with the one it is now. */
function bareIn({ deck }: DeckRead, kept: ReadonlyMap<SlideModel, SlideModel>, fresh: readonly SlideModel[]): Bare[] {
  const own = [...kept].flatMap(([old, now]) => {
    const layout = layoutOf(deck, now);
    return now.hidden || layout === null || isTitleLayout(layout) ? [] : [{ old, now }];
  });
  const isWay = (all: typeof own, foot: Foot): boolean => all.length >= OTHERS && all.every(({ old, now }) => shows(old, foot) && shows(now, foot));
  return fresh.flatMap((slide): Bare[] => {
    const layout = layoutOf(deck, slide);
    if (layout === null || !isBody(deck, slide)) return [];
    const like = own.filter(({ now }) => now.layout === slide.layout);
    const lacks = FEET.filter((foot) => !shows(slide, foot) && placesOn(slide, foot).length === 0 && placesIn(layout.placeholders, foot).length > 0 && (isWay(like, foot) || isWay(own, foot)));
    const at = deck.slides.indexOf(slide);
    const far = (s: SlideModel): number => Math.abs(deck.slides.indexOf(s) - at) + (s.layout === slide.layout ? 0 : deck.slides.length);
    const from = own.map((o) => o.now).filter((s) => lacks.every((foot) => placesOn(s, foot).some((idx) => placesIn(layout.placeholders, foot).includes(idx))));
    return lacks.length === 0 || from.length === 0 ? [] : [{ slide, lacks, from: from.toSorted((a, b) => far(a) - far(b)) }];
  });
}

export function newFoot({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const { to, fresh } = slidesNow(was, now);
  const bare = bareIn(now, to, fresh);
  const [first] = bare;
  if (first === undefined) return [];
  const number = (s: SlideModel): number => now.deck.slides.indexOf(s) + 1;
  const at = (all: readonly Bare[]): string => slidesOf(all.map((b) => ({ key: "", slide: number(b.slide) })));
  const words = (lacks: readonly Foot[]): string => listed(lacks.map((f) => f.word));
  const groups = [...Map.groupBy(bare, (b) => words(b.lacks))];
  const kinds = FEET.filter((f) => bare.some((b) => b.lacks.includes(f)));
  // One slide to copy from where its places fit all the new ones, else the nearest that fits for each.
  const source = first.from.find((s) => bare.every((b) => b.from.includes(s)));
  const [from, of] =
    source === undefined
      ? [listed(bare.map((b) => `slide ${number(b.from[0] ?? b.slide)} for slide ${number(b.slide)}`)), "that slide's placeholders"]
      : [`slide ${number(source)}`, `prs.slides[${number(source) - 1}].placeholders`];
  return [
    {
      ...{ key: "new foot", at: at(bare), rank: 2 },
      seen: `new, and without the ${groups.length === 1 ? words(kinds) : listed(groups.map(([what, all]) => `${what} (${at(all)})`))} that the deck's other slides show`,
      fix: `Copy ${kinds.length === 1 ? "it" : "them"} from ${from} (python-pptx: for each q of ${of} whose placeholder_format.type is ${kinds.map((f) => f.python).join(" or ")}, append copy.deepcopy(q._element) to the new slide's shapes._spTree${groups.length === 1 ? "" : " where that has none of the type"}, with a shape id that no other shape there has)`,
    },
  ];
}
