// What a script's source leaves in a deck's words: Markdown's marks, "**Bring a rope**", a program's codes, "Pier A\\nPier
// B", a value as it writes one out, "['Larch', 'Lowe']", and in a table's cell its word for no value, "nan". One line a
// kind. A deck about such marks means them, and so do letters in a face for code; what the old deck showed is its owner's.
import { aboutMarkup, bodyWords, every, isOwnMark, lessTimes, markupOf, type DeckRead, type Finding, type Markup } from "@agentic-office/service/ao/check";
import { plainText } from "@agentic-office/service/core/pieces";
import type { PieceModel, SlideModel, TextBody } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { slidesOf, type Spot } from "./said-once.ts";
import { LEFT, MENDS, namedMarkup } from "./word-markup.ts";

const CODE_FACE = /courier|consol|mono|menlo|monaco|lucida sans typewriter/iu;

interface Mark extends Spot, Markup {}

const isCode = (p: TextBody["paragraphs"][number]): boolean => p.runs.some((r) => "props" in r && CODE_FACE.test(JSON.stringify(r.props.font ?? "")));

/** The texts a piece shows: a paragraph each, and a cell's as one. */
const textsOf = (p: PieceModel): { readonly text: string; readonly cell: boolean }[] => [
  ...(p.text?.paragraphs ?? []).filter((x) => !isCode(x)).map((x) => ({ text: plainText(x).trim(), cell: false })),
  ...(p.table?.rows ?? []).flatMap((r) => r.cells.filter((c) => c.text?.paragraphs.some(isCode) !== true).map((c) => ({ text: bodyWords(c.text), cell: true }))),
];

const marksOn = (s: SlideModel, slide: number): Mark[] =>
  every(s.pieces).flatMap((p) => (p.hidden ? [] : textsOf(p).flatMap(({ text, cell }) => markupOf(text, cell).map((m) => ({ ...m, slide, key: m.words })))));

function marksIn({ deck }: DeckRead): readonly Mark[] {
  const texts = deck.slides.flatMap((s) => every(s.pieces).flatMap((p) => textsOf(p).map((t) => t.text)));
  return texts.some(aboutMarkup) ? [] : lessTimes(deck.slides.flatMap((s, i) => marksOn(s, i + 1)), texts);
}

export function deckMarkup({ was, now }: DeckLook): Finding[] {
  const all = marksIn(now);
  const had = was === null || all.length === 0 ? [] : marksIn(was);
  return [...Map.groupBy(all.filter((m) => !isOwnMark(m, had)), (m) => m.kind)].map(([kind, marks]) => ({
    ...{ key: `markup ${kind}`, at: slidesOf(marks), rank: 1 },
    seen: kind === "empty" ? `${marks.length === 1 ? "a cell shows" : `${String(marks.length)} cells show`} ${namedMarkup(marks)}, ${LEFT[kind]}` : `${LEFT[kind]} stand in the words: ${namedMarkup(marks)}`,
    fix: MENDS[kind],
  }));
}
