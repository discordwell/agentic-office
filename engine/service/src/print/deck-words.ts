// The words a deck's slides and speaker notes hold that its drawing lacks, slide by slide. Not judged: a piece that is
// hidden, stands wholly off the slide or bends its words as WordArt does, whose letters a PDF holds as shapes, and what
// a field shows, which a drawing works out.
import type { DeckModel, PieceModel, SlideModel } from "../core/pml/index.ts";
import type { ParagraphModel, TextBody } from "../core/pml/model-text.ts";
import { lackingWords, shownOn, type Lacking } from "./held.ts";
import type { ReadPage } from "./pages-read.ts";

const wordsOf = (p: ParagraphModel): string =>
  p.runs.map((r) => (r.kind === "text" ? r.text : " ")).join("");
const texts = (body: TextBody | null): string[] => (body?.paragraphs ?? []).map(wordsOf);

function pieceTexts(p: PieceModel, deck: DeckModel): string[] {
  if (p.hidden || p.alternate) return [];
  const { x, y, w, h } = p.box;
  const off = x + w <= 0 || y + h <= 0 || x >= deck.size.cx || y >= deck.size.cy;
  if (off && p.boxFrom !== "none") return [];
  const warp = p.text?.bodyPr.warp ?? null;
  const own = warp === null || warp === "textNoShape" ? texts(p.text) : [];
  const cells = p.table?.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.text))) ?? [];
  return [...own, ...cells, ...p.children.flatMap((k) => pieceTexts(k, deck))];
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
    const slideWords = lackingWords(slide.pieces.flatMap((p) => pieceTexts(p, deck)), shown);
    const notes = withNotes ? lackingWords(texts(slide.notes?.body ?? null), shown) : [];
    return [
      ...(slideWords.length === 0 ? [] : [{ where: `slide ${number}`, words: slideWords }]),
      ...(notes.length === 0 ? [] : [{ where: `slide ${number}'s notes`, words: notes }]),
    ];
  });
}
