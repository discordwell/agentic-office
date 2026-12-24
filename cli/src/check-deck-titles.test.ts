// ao check on the titles of a deck: one made from nothing whose headings are text boxes all, and a title or a text set
// higher or lower in its place than the layout and the slides beside it have it.
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import type { GPiece, GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** The deck with these days of its making and its last change. */
const dated = (bytes: Uint8Array, made: string, changed: string): Uint8Array =>
  partsRewritten(bytes, () => ["/docProps/core.xml" as PartName], (x) => x.replace(/(<dcterms:created[^>]*>)[^<]*/u, (_, tag: string) => `${tag}${made}`).replace(/(<dcterms:modified[^>]*>)[^<]*/u, (_, tag: string) => `${tag}${changed}`));

describe("ao check on a new deck whose slides have no titles", () => {
  const blank = (heading: string, ...pieces: GPiece[]): GSlide => ({ layout: "Blank", pieces: [boxOf("Head", 0.4, heading, { size: 32, bold: true }), ...pieces] });
  const words = boxOf("Words", 3, "The punts leave from the lower stage", { size: 18 });
  const deck = (...slides: readonly GSlide[]): Uint8Array => smallDeck("Punts", slides);
  const THREE = ["Where we go", "What it costs", "How to book"].map((h) => blank(h, words));

  it("says so once, with a layout that has a place for them", async () => {
    const said = [
      '- the deck: none of its 3 slides has a title of its own: the headings, as "What it costs" on slide 2, are text boxes, so the outline, a list of the slides and a screen reader find no title. Put each heading in the title place of its slide, where it stands and in the look it has now, on the layout "Title Only", which has one (python-pptx: slide.shapes.title).',
    ];
    expect(await checkLines(deck(...THREE))).toEqual(said);
    // python-pptx's own empty deck was saved so long after it was made.
    expect(await checkLines(dated(deck(...THREE), "2013-01-27T09:14:16Z", "2013-01-27T09:15:58Z"))).toEqual(said);
  });

  it("says nothing where a slide has one, of two slides, of slides with no heading, nor of a deck somebody saved or had so", async () => {
    expect(await checkLines(deck(...THREE, { layout: "Title Only", pieces: [titleOf("Thank you")] }))).toEqual([]);
    expect(await checkLines(deck(...THREE.slice(1)))).toEqual([]);
    expect(await checkLines(deck(...[1, 2, 3].map((): GSlide => ({ layout: "Blank", pieces: [words] }))))).toEqual([]);
    expect(await checkLines(dated(deck(...THREE), "2026-01-15T09:00:00Z", "2026-01-22T09:00:00Z"))).toEqual([]);
    expect(await checkLines(deck(...THREE, blank("Who we are", words)), deck(...THREE))).toEqual([]);
  });
});

describe("ao check on a title set otherwise in its place than its layout has it", () => {
  const chapter = (title: string, under: string): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf([under])] });
  const deck = (...titles: readonly string[]): Uint8Array => smallDeck("Punts", titles.map((t) => chapter(t, "What it was like")));
  const low = (bytes: Uint8Array, n: number): Uint8Array =>
    partsRewritten(bytes, (d) => d.slides.slice(n - 1, n).map((s) => s.part), (x) => x.replaceAll(/<a:bodyPr\b[^>]*?(\/?)>/gu, '<a:bodyPr anchor="b"$1>'));

  it("names the slide and those that keep to the layout", async () => {
    const [old, now] = [deck("The river", "The punts"), deck("The river", "The punts", "The crew")];
    expect(await checkLines(low(now, 3), old)).toEqual([
      '- slide 3 "The crew": its title and its text stand at the foot of their places, where the layout, and with it slides 1 and 2, has the title in the middle and the text at the top. Take the anchor off those texts, so that the layout sets it (python-pptx: text_frame.vertical_anchor = None).',
    ]);
    expect(await checkLines(now, old)).toEqual([]);
  });

  it("says nothing of one that the old deck had so, nor where fewer than two slides show the layout's way", async () => {
    const all = deck("The river", "The punts", "The crew");
    expect(await checkLines(low(all, 3), low(all, 3))).toEqual([]);
    expect(await checkLines(low(deck("The river", "The crew"), 2), deck("The river"))).toEqual([]);
  });
});
