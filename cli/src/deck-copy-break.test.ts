// A new card written as a copy of the card above it takes the line breaks its words hold: ↵ in one of its paragraphs,
// or on its own line, is written as a line break between the words, and the copy holds the words its lines give,
// never the copied card's in their place.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914400;

/** Slide 1 with a rounded tile of three paragraphs, 2.00 × 1.60 in at x 1.00 y 4.50 in. */
const cardOn = (bytes: Uint8Array): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="970" name="tile 970"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${4.5 * EMU}"/><a:ext cx="${2 * EMU}" cy="${1.6 * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="lt2"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>${["brisk", "two wicks", "tin hood"].map((w) => `<a:p><a:r><a:rPr lang="en-US" sz="1400"/><a:t>${w}</a:t></a:r></a:p>`).join("")}</p:txBody></p:sp></p:spTree>`,
      ),
  );

/** The paragraphs of each rounded card on slide 1 of the saved file, a line break shown as ↵, cards by first words. */
function cardsIn(file: string): string[][] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  const part = deck.ok ? deck.model.slides[0]?.part : undefined;
  const read = part === undefined ? undefined : partXml(opened.doc, part);
  if (read === undefined || !read.ok) throw new Error("no slide 1");
  return [...read.xml.text.matchAll(/<p:sp>(?:(?!<\/p:sp>).)*?prst="roundRect"(?:(?!<\/p:sp>).)*<\/p:sp>/gsu)].map(
    ([sp]) =>
      [...sp.matchAll(/<a:p>((?:(?!<\/a:p>).)*)<\/a:p>/gsu)].map(([, p]) =>
        (p ?? "").replace(/<a:br\b(?:[^>]*\/>|(?:(?!<\/a:br>).)*<\/a:br>)/gsu, "↵").replace(/<\/a:t>/gu, "").replace(/<[^>]+>/gu, ""),
      ),
  ).sort((a, b) => (a[0] ?? "").localeCompare(b[0] ?? ""));
}

/** The deck opened, with `added` written under slide 1's card, and saved: the save's receipt. */
async function savedWith(file: string, added: readonly string[]): Promise<string> {
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const card = lines.findIndex((l) => /^\{[a-z0-9]+\} rounded rectangle · /u.test(l));
  expect(card).toBeGreaterThanOrEqual(0);
  let end = card + 1;
  while (/^ {2}/u.test(lines[end] ?? "")) end++;
  lines.splice(end, 0, ...added);
  writeFileSync(path, lines.join("\n"));
  return (await ao("save", file)).text;
}

it("writes ↵ in a new copied card's paragraphs as a line break, and the copy holds no copied words", async () => {
  const file = written("wick tiles.pptx", cardOn(generatedDeck("briefing.6")));
  const saved = await savedWith(file, [
    "rounded rectangle · x 4.00 y 4.50 w 2.00 h 1.60",
    "  steady",
    "  four wicks↵brass hood↵spare glass",
    "  oil can",
    "rounded rectangle · x 7.00 y 4.50 w 2.00 h 1.60: five wicks↵iron hood",
  ]);
  expect(saved).not.toMatch(/raw line break|Not written|not written/u);
  expect(cardsIn(file)).toEqual([
    ["brisk", "two wicks", "tin hood"],
    ["five wicks↵iron hood"],
    ["steady", "four wicks↵brass hood↵spare glass", "oil can"],
  ]);
  const again = await reread(file, 1);
  expect(again).toMatch(/^ {2}\{[a-z0-9]+\} four wicks↵brass hood↵spare glass$/mu);
});

it("says which copied words a new card keeps where a paragraph of its own is not written", async () => {
  const file = written("wick tiles.pptx", cardOn(generatedDeck("briefing.6")));
  const saved = await savedWith(file, [
    "rounded rectangle · x 4.00 y 4.50 w 2.00 h 1.60",
    "  steady",
    "  four <span> wicks",
    "  oil can",
  ]);
  expect(saved).toMatch(
    /its paragraph 2 set to "four <span> wicks"\. Not written, so the copy holds \{[a-z0-9]+\}'s "two wicks" there: /u,
  );
});
