// ao check on a text drawn as small as it had to be when its place held more: PowerPoint keeps the stored scale of a
// box until somebody types in it, so the lines left of a split slide stay small on a half-empty one.
import { afterEach, expect, it } from "vitest";
import type { GPiece, GSlide } from "@agentic-office/bench/generator/pptx";
import { editedPart } from "./testing/book-part.ts";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const RULES = ["the north pier", "the south pier", "the ferry office", "the boat shed", "the coal quay", "the slipway", "the harbour road"].flatMap((place) => [
  `Ring the bell at ${place} before the first boat is let down`,
  `Lock ${place} at night, and hang the key on its own hook`,
]);
/** A slide with these lines in its content place, which is drawn at `scale` percent. */
function slide(title: string, lines: readonly string[], scale: number | null): GSlide {
  const content = contentOf(lines);
  const shrunk: GPiece = content.kind === "shape" && content.body !== undefined && scale !== null ? { ...content, body: { ...content.body, autofit: "shrink", fontScale: scale } } : content;
  return { layout: "Title and Content", pieces: [titleOf(title), shrunk] };
}
const savedBy = (program: string, deck: Uint8Array): Uint8Array =>
  editedPart(deck, "docProps/app.xml", (xml) => xml.replace(/<Application>[^<]*/u, `<Application>${program}`));
const [first, second] = [RULES.slice(0, 5), RULES.slice(5, 10)];
const crowded = smallDeck("Rules", [slide("The rules of the quay", RULES, 62), slide("Who to ask", ["Aske Wrenby, at the office"], null)]);

it("names the slides made of a crowded one that keep its scale, with the size they are drawn in", async () => {
  const split = smallDeck("Rules", [slide("The rules by day", first, 62), slide("The rules by night", second, 62), slide("Who to ask", ["Aske Wrenby, at the office"], null)]);
  expect(await checkLines(split, crowded)).toEqual([
    expect.stringMatching(
      /^- slides 1 and 2: the text is still drawn at 62 percent, in 1\d(?:\.\d)? pt, as when its place held more, and it fits at its full \d\d pt; PowerPoint keeps that scale until somebody types there\. Take fontScale and lnSpcReduction off its a:normAutofit\.$/u,
    ),
  ]);
});

it("says nothing where the words still need the scale, where the slide stood so, or where the scale is gone", async () => {
  expect(await checkLines(crowded, smallDeck("Rules", [slide("The rules of the quay", RULES.slice(0, 13), 62)]))).toEqual([]);
  const stood = smallDeck("Rules", [slide("The rules by day", first, 62)]);
  expect(await checkLines(smallDeck("Rules", [slide("The rules by day", first, 62), slide("Who to ask", ["Aske Wrenby, at the office"], null)]), stood)).toEqual([]);
  expect(await checkLines(smallDeck("Rules", [slide("The rules by day", first, 100)]), crowded)).toEqual([]);
  expect(await checkLines(smallDeck("Rules", [slide("The rules by day", first, 90)]), crowded)).toEqual([]);
  // A scale of the program's own, which the old deck has nowhere.
  expect(await checkLines(savedBy("LibreOffice/26.2", smallDeck("Rules", [slide("The rules by day", first, 71)])), crowded)).toEqual([]);
  expect(await checkLines(savedBy("Slide Mill", smallDeck("Rules", [slide("The rules by day", first, 71)])), crowded)).toEqual([]);
});

it("names a scale that a script wrote for a text that fits without", async () => {
  expect(await checkLines(smallDeck("Rules", [slide("The rules by day", first, 71)]), crowded)).toEqual([
    expect.stringMatching(/^- slide 1: the text is drawn at 71 percent, in \d\d(?:\.\d)? pt, and it fits at its full \d\d pt; PowerPoint keeps that scale until somebody types there\. Take fontScale and lnSpcReduction off/u),
  ]);
});
