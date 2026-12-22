// The facts of a piece's line in the words people have for them: a size with no `text` before it, a side after `align`,
// a colour by its name in English, a border in pixels. Each is set as the folder's own words set it, on a new text box
// or shape and on one that stands.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function opened(): Promise<string> {
  const file = written("Heddle.pptx", smallDeck("Heddle", [{ layout: "Title Only", pieces: [titleOf("Warp and weft")] }]));
  await ao("open", file);
  return file;
}

const FACTS: readonly (readonly [string, RegExp])[] = [
  ["size 20 pt", /<a:rPr\b[^>]*\bsz="2000"/u],
  ["font size: 20", /<a:rPr\b[^>]*\bsz="2000"/u],
  ["20pt", /<a:rPr\b[^>]*\bsz="2000"/u],
  ["align right", /<a:pPr\b[^>]*\balgn="r"/u],
  ["right aligned", /<a:pPr\b[^>]*\balgn="r"/u],
  ["color navy", /<a:rPr\b[^>]*>\s*<a:solidFill><a:srgbClr val="000080"\/>/u],
  ["text colour: accent2", /<a:rPr\b[^>]*>\s*<a:solidFill><a:schemeClr val="accent2"\/>/u],
  ["background #F4F1EA", /<p:spPr>(?:(?!<\/p:spPr>).)*<a:solidFill><a:srgbClr val="F4F1EA"\/>/su],
  ["border 2px 1F3A5F", /<a:ln w="19050"[^>]*><a:solidFill><a:srgbClr val="1F3A5F"\/>/u],
];
const LINE = "x 1.00 y 2.00 w 4.00 h 0.80";

it.each(["text box", "rectangle"].flatMap((piece) => FACTS.map(([fact, xml]) => [piece, fact, xml] as const)))(
  "a new %s takes %s",
  async (piece, fact, xml) => {
    const file = await opened();
    pieceAdded(file, 1, `${piece} · ${LINE} · ${fact}: Throw the shuttle`);
    expect((await ao("save", file)).text).not.toMatch(/not written|Not written/u);
    expect(deckPart(file, "ppt/slides/slide1.xml").split("<p:sp>").at(-1)).toMatch(xml);
  },
);

it.each(["size 20 pt", "align right", "color navy"].map((f) => [f, FACTS.find(([x]) => x === f)?.[1] ?? /^$/u] as const))(
  "a text box that stands takes %s",
  async (fact, xml) => {
    const file = await opened();
    pieceAdded(file, 1, `text box · ${LINE}: Throw the shuttle`);
    await ao("save", file);
    edit(file, 1, /^\{\w+\} text box/u, (l) => l.replace(": Throw", ` · ${fact}: Throw`));
    expect((await ao("save", file)).text).not.toMatch(/not written|Not written/u);
    expect(deckPart(file, "ppt/slides/slide1.xml").split("<p:sp>").at(-1)).toMatch(xml);
  },
);

it("leaves a fact it does not know to be told", async () => {
  const file = await opened();
  pieceAdded(file, 1, `text box · ${LINE} · glow: Throw the shuttle`);
  expect((await ao("save", file)).text).toContain('"glow"');
  expect(readFileSync(slidePath(file, 1), "utf8")).toContain("· glow: Throw the shuttle");
});
