// ao check on words in the colour they stand on: a text box, a card, a title on a gradient, and a table whose look comes of its style.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GColor, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const WHITE: GColor = { rgb: "FFFFFF" };
const slide = (...pieces: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf("Fares"), ...pieces] });
const deck = (...pieces: GPiece[]): Uint8Array => smallDeck("Ferry", [slide(...pieces)]);
const words = (color?: GColor): GPiece => boxOf("Note", 3, "Tickets are sold on board", { size: 18, ...(color === undefined ? {} : { color }) });
const card = (fill: GColor, color: GColor): GPiece => ({
  ...{ kind: "shape", name: "Card", geom: "roundRect", box: box(1, 2, 5, 1.5), fill },
  body: { paras: [{ runs: [{ text: "Tickets are sold on board", size: 18, color }] }] },
});
const slideXml = (bytes: Uint8Array, edit: (xml: string) => string): Uint8Array => partsRewritten(bytes, (d) => d.slides.map((s) => s.part), edit);

describe("ao check on words in the colour they stand on", () => {
  it("names a text box's words, once for all slides, and not those the old deck had", async () => {
    const line = '- slide 1: the words "Tickets are sold on board" cannot be seen, white on white. Give them a dark colour.';
    expect(await checkLines(deck(words(WHITE)))).toEqual([line]);
    expect(await checkLines(deck(words(WHITE)), deck(words()))).toEqual([line]);
    expect(await checkLines(deck(words(WHITE)), deck(boxOf("Note", 3, "Tickets are sold at the kiosk", { size: 18, color: WHITE })))).toEqual([]);
    expect(await checkLines(smallDeck("Ferry", [slide(words(WHITE)), slide(boxOf("Hours", 3, "From seven to nine", { color: WHITE }))]))).toEqual([
      '- slides 1 and 2: the words "Tickets are sold on board" and "From seven to nine" cannot be seen, white on white. Give them a dark colour.',
    ]);
  });

  it("looks at words that are said to stand in no shape, which is no WordArt", async () => {
    const flat = (bytes: Uint8Array): Uint8Array => slideXml(bytes, (x) => x.replace(/<a:bodyPr([^>]*)\/>/gu, '<a:bodyPr$1><a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp></a:bodyPr>').replace(/(<a:bodyPr[^>/]*>)(?!<a:prstTxWarp)/gu, '$1<a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp>'));
    expect(await checkLines(flat(deck(words(WHITE))))).toEqual(['- slide 1: the words "Tickets are sold on board" cannot be seen, white on white. Give them a dark colour.']);
    expect(await checkLines(deck(words(WHITE)), flat(deck(words(WHITE))))).toEqual([]);
    const file = written("Ferry.pptx", flat(deck(words())));
    await ao("open", file);
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/^\{\w+\} text box (?!.*WordArt).*: Tickets are sold on board$/mu);
  });

  it("names a dark card's dark words, and none of them in white", async () => {
    expect(await checkLines(deck(card({ rgb: "20242C" }, { rgb: "101418" })))).toEqual([
      '- slide 1: the words "Tickets are sold on board" can hardly be read, 101418 on 20242C. Give them a light colour.',
    ]);
    expect(await checkLines(deck(card({ rgb: "20242C" }, WHITE)))).toEqual([]);
    const panel: GPiece = { kind: "shape", name: "Panel", geom: "rect", box: box(0.8, 2.6, 8, 1.5), fill: { rgb: "20242C" } };
    expect(await checkLines(deck(panel, words({ rgb: "101418" })))).toEqual([expect.stringMatching(/can hardly be read, 101418 on 20242C\./u)]);
    expect(await checkLines(deck(panel, words(WHITE)))).toEqual([]);
  });

  it("names words nearly in the colours of the gradient under them, by its colours where they stand", async () => {
    // The title, in its layout's 14304A, stands at the slide's top; a gradient keeps its first colour for half its way.
    const gradient = (top: string, foot: string, angle = 90): string =>
      `<a:gradFill><a:gsLst><a:gs pos="50000"><a:srgbClr val="${top}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${foot}"/></a:gs></a:gsLst><a:lin ang="${angle * 60_000}" scaled="0"/></a:gradFill>`;
    const behind = (fill: string): Uint8Array => slideXml(deck(), (x) => x.replace(/(<p:cSld[^>]*>)/u, `$1<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`));
    const line = '- slide 1: the words "Fares" can hardly be read, 14304A on a gradient of nearly that colour. Give them a light colour.';
    expect(await checkLines(behind(gradient("0F2438", "24466B")))).toEqual([line]);
    expect(await checkLines(behind(gradient("0F2438", "FFFFFF")))).toEqual([line]);
    expect(await checkLines(behind(gradient("0F2438", "FFFFFF", 270)))).toEqual([]);
    expect(await checkLines(behind(gradient("8FB4D9", "FFFFFF")))).toEqual([]);
    const plain = deck(card({ rgb: "20242C" }, { rgb: "F4EFE6" }));
    const pale = slideXml(plain, (x) => x.replace('<a:solidFill><a:srgbClr val="20242C"/></a:solidFill>', gradient("FFFFFF", "F1E9DA", 0)));
    expect(await checkLines(pale)).toEqual([expect.stringMatching(/"Tickets are sold on board" can hardly be read, F4EFE6 on a gradient of nearly that colour\. Give them a dark colour\./u)]);
  });

  it("reads a link in the theme's colour for links, not its own", async () => {
    const link = (color: GColor): GPiece => boxOf("Site", 3, "Book a crossing", { color, link: { url: "https://ferry.example" } });
    expect(await checkLines(deck(link(WHITE)))).toEqual([]);
    const panel: GPiece = { kind: "shape", name: "Panel", geom: "rect", box: box(0.8, 2.6, 8, 1.5), fill: { rgb: "0563C1" } };
    expect(await checkLines(deck(panel, link(WHITE)))).toEqual([expect.stringMatching(/the words "Book a crossing" cannot be seen, 0563C1 on 0563C1\./u)]);
  });

  it("says nothing of colours that differ in hue, of marked words, nor of a slide whose piece comes by a click", async () => {
    expect(await checkLines(deck(card({ rgb: "2F55C8" }, { rgb: "D02020" })))).toEqual([]);
    const marked = slideXml(deck(words(WHITE)), (x) => x.replace(/(<a:srgbClr val="FFFFFF"\/><\/a:solidFill>)(?=<\/a:rPr><a:t>Tickets)/u, '$1<a:highlight><a:srgbClr val="14304A"/></a:highlight>'));
    expect(await checkLines(marked)).toEqual([]);
    const clicked = smallDeck("Ferry", [{ ...slide(words(WHITE)), animate: [{ piece: "Note", by: "piece" }] }]);
    expect(await checkLines(clicked)).toEqual([]);
  });
});

const TABLE: GPiece = { kind: "table", name: "Fares table", box: box(1, 2, 8, 1.5), rows: [["Ticket", "Price"], ["Adult", "4.00"], ["Child", "free"]] };
/** The table in a style the deck names by its id and does not hold, as scripts leave it, its head's words white. */
const styled = (id: string, head: boolean): Uint8Array =>
  slideXml(deck(TABLE), (x) =>
    x
      .replace(/<a:tableStyleId>[^<]*/u, `<a:tableStyleId>${id}`)
      .replace('firstRow="1"', `firstRow="${head ? 1 : 0}"`)
      .replace(/<a:rPr([^>]*)\/>(?=<a:t>(?:Ticket|Price)<)/gu, '<a:rPr$1><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'),
  );
const MEDIUM_2 = "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}";
const NO_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";

describe("ao check on a table's words in the colour of their cells", () => {
  it("names a white head on a style that draws no head there", async () => {
    expect(await checkLines(styled(NO_STYLE, true))).toEqual([
      '- slide 1: the words "Ticket" and "Price" in a table cannot be seen, white on white. Give them a dark colour, or their cells a dark fill.',
    ]);
    expect(await checkLines(styled(MEDIUM_2, false))).toEqual([
      expect.stringMatching(/^- slide 1: the words "Ticket" and "Price" in a table can hardly be read, white on [0-9A-F]{6}\. Give them a dark colour, or their cells a dark fill\.$/u),
    ]);
  });

  it("says nothing where the style draws the head dark", async () => {
    expect(await checkLines(styled(MEDIUM_2, true))).toEqual([]);
  });
});
