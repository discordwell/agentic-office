// A deck made from nothing in which no slide has a title of its own, as a script leaves one that draws every heading in a
// text box on an empty layout: it looks right, and the outline, the list of slides to link to and a screen reader find
// no title on any slide. Told where most of its slides show a heading, by its size and its place, and of a deck that a
// program wrote and nobody has saved since: one that a person keeps so is theirs.
import { bodyWords, cut, slideWords, unsavedSince, type Finding } from "@agentic-office/service/ao/check";
import { effectiveRun, type DeckModel, type PieceModel, type SlideModel, type TextBody } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

/** Slides from which on a deck is one to find one's way in. */
const SLIDES = 3;
/** The share of them that show a heading. */
const HEADED = 0.6;
/** The most letters of a heading, and the part of the slide, from its top, in which it begins. */
const LETTERS = 100;
const TOP = 0.35;

const isTitle = (type: string | undefined): boolean => type === "title" || type === "ctrTitle";

interface Text {
  readonly words: string;
  readonly size: number;
  readonly top: number;
}

const textsOf = (deck: DeckModel, slide: SlideModel): Text[] => {
  const within = (pieces: readonly PieceModel[], path: readonly number[]): Text[] =>
    pieces.flatMap((p, i) => {
      const at = [...path, i];
      return p.hidden ? [] : [...(p.text === null ? [] : textOf(at, p, p.text)), ...within(p.children, at)];
    });
  const textOf = (piece: readonly number[], p: PieceModel, body: TextBody): Text[] => {
    const words = bodyWords(body);
    const sizes = body.paragraphs.flatMap((para, k) => para.runs.flatMap((r, n) => (r.kind === "text" && r.text.trim() !== "" ? [effectiveRun(deck, slide, { piece }, k, n).sizePt] : [])));
    return !/\p{L}{2}/u.test(words) || sizes.length === 0 ? [] : [{ words, size: Math.max(...sizes), top: p.box.y }];
  };
  return within(slide.pieces, []);
};

/** The words in the largest letters of a slide, where they stand at its top; null where none stand out so. */
function headingOf(deck: DeckModel, slide: SlideModel): string | null {
  const [first, second] = textsOf(deck, slide).toSorted((a, b) => b.size - a.size);
  return first === undefined || first.size === second?.size || first.words.length > LETTERS || first.top > TOP * deck.size.cy ? null : first.words;
}

const titled = (s: SlideModel): boolean => s.pieces.some((p) => isTitle(p.placeholder?.type) && bodyWords(p.text) !== "");

/** The layout with a title and the fewest places beside it. */
const layoutFor = ({ masters }: DeckModel): string | null =>
  masters.flatMap((m) => m.layouts).filter((l) => l.placeholders.some((p) => p.type === "title")).toSorted((a, b) => a.placeholders.length - b.placeholders.length)[0]?.name ?? null;

export function noTitles({ was, now: { deck, doc } }: DeckLook): Finding[] {
  const shown = deck.slides.filter((s) => !s.hidden && slideWords(s) !== "");
  if (was !== null || shown.length < SLIDES || deck.slides.some(titled) || !unsavedSince(doc)) return [];
  const headed = shown.flatMap((s) => {
    const words = headingOf(deck, s);
    return words === null ? [] : [{ words, slide: deck.slides.indexOf(s) + 1 }];
  });
  const [, one = headed[0]] = headed;
  if (one === undefined || headed.length < HEADED * shown.length) return [];
  const layout = layoutFor(deck);
  return [
    {
      key: "no titles",
      at: "the deck",
      seen: `none of its ${deck.slides.length} slides has a title of its own: the headings, as "${cut(one.words)}" on slide ${one.slide}, are text boxes, so the outline, a list of the slides and a screen reader find no title`,
      fix: `Put each heading in the title place of its slide, where it stands and in the look it has now, on ${layout === null ? "a layout that has such a place" : `the layout "${layout}", which has one`} (python-pptx: slide.shapes.title)`,
      rank: 2,
    },
  ];
}
