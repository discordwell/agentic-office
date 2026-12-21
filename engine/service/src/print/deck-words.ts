// The words a deck's slides and speaker notes hold that its drawing lacks, slide by slide, and the faces they are set
// in. Not judged: a piece that is hidden, stands wholly off the slide or bends its words as WordArt does, whose letters
// a PDF holds as shapes, and what a field shows, which a drawing works out.
import { effectiveRun, type DeckModel, type PieceModel, type SlideModel, type TextAt } from "../core/pml/index.ts";
import type { ParagraphModel, TextBody } from "../core/pml/model-text.ts";
import type { FaceText } from "./fonts.ts";
import { lackingWords, shownOn, type Lacking } from "./held.ts";
import type { ReadPage } from "./pages-read.ts";

const wordsOf = (p: ParagraphModel): string =>
  p.runs.map((r) => (r.kind === "text" ? r.text : " ")).join("");
const texts = (body: TextBody | null): string[] => (body?.paragraphs ?? []).map(wordsOf);

interface Placed {
  readonly body: TextBody | null;
  readonly at: TextAt;
}

/** The text bodies of the pieces that a drawing shows as text, each with its place on the slide. */
function bodiesOf(pieces: readonly PieceModel[], deck: DeckModel, path: readonly number[] = []): Placed[] {
  return pieces.flatMap((p, i) => pieceBodies(p, deck, [...path, i]));
}

function pieceBodies(p: PieceModel, deck: DeckModel, piece: readonly number[]): Placed[] {
  if (p.hidden || p.alternate) return [];
  const { x, y, w, h } = p.box;
  const off = x + w <= 0 || y + h <= 0 || x >= deck.size.cx || y >= deck.size.cy;
  if (off && p.boxFrom !== "none") return [];
  const warp = p.text?.bodyPr.warp ?? null;
  const own = warp === null || warp === "textNoShape" ? [{ body: p.text, at: { piece } }] : [];
  const cells = p.table?.rows.flatMap((r, i) =>
    r.cells.map((c, j) => ({ body: c.text, at: { piece, cell: [i, j] as const } })),
  );
  return [...own, ...(cells ?? []), ...bodiesOf(p.children, deck, piece)];
}

/** The words of the slides drawn, and of their notes when drawn, each run with its face. */
export function deckFaces(deck: DeckModel, numbers: readonly number[], withNotes: boolean): FaceText[] {
  return [...new Set(numbers)].flatMap((number) => {
    const slide = deck.slides[number - 1];
    if (slide === undefined) return [];
    const notes: Placed[] = withNotes ? [{ body: slide.notes?.body ?? null, at: { notes: true } }] : [];
    return [...bodiesOf(slide.pieces, deck), ...notes].flatMap(({ body, at }) =>
      (body?.paragraphs ?? []).flatMap((p, k) =>
        p.runs.flatMap((r, j) =>
          r.kind === "text" ? [{ face: effectiveRun(deck, slide, at, k, j).face, text: r.text }] : [],
        ),
      ),
    );
  });
}

/** `numbers`: the slide each page is of. Nothing is said of pages that do not match the slides. */
export function deckLacks(
  deck: DeckModel,
  numbers: readonly number[],
  pages: readonly ReadPage[],
  withNotes: boolean,
): Lacking[] {
  if (pages.length !== numbers.length) return [];
  return [...new Set(numbers)].flatMap((number): Lacking[] => {
    const slide: SlideModel | undefined = deck.slides[number - 1];
    if (slide === undefined) return [];
    const shown = shownOn(pages.filter((_, i) => numbers[i] === number));
    const slideWords = lackingWords(bodiesOf(slide.pieces, deck).flatMap((b) => texts(b.body)), shown);
    const notes = withNotes ? lackingWords(texts(slide.notes?.body ?? null), shown) : [];
    return [
      ...(slideWords.length === 0 ? [] : [{ where: `slide ${number}`, words: slideWords }]),
      ...(notes.length === 0 ? [] : [{ where: `slide ${number}'s notes`, words: notes }]),
    ];
  });
}
