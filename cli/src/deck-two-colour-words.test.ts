// A card whose words have two colours shows them as `words tx2, 000000 on lt2`, and one whose words have two sizes as
// `text 14–16 pt`. Such a line written back unchanged is no change, and the same form written on a card whose words
// have one is refused saying what such a card takes, never that the form is no colour or no size.
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914400;
const BLACK = '<a:srgbClr val="000000"/>';
const TX2 = '<a:schemeClr val="tx2"/>';

const para = (words: string, colour: string, size = 1600): string =>
  `<a:p><a:r><a:rPr lang="en-US" sz="${size}"><a:solidFill>${colour}</a:solidFill></a:rPr><a:t>${words}</a:t></a:r></a:p>`;

const card = (id: number, x: number, paras: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="tile ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x * EMU}" y="${4.5 * EMU}"/><a:ext cx="${2 * EMU}" cy="${1.6 * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="lt2"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>${paras}</p:txBody></p:sp>`;

/** Slide 1 with a card of black and tx2 words, then a card of black words alone. */
const cardsOn = (bytes: Uint8Array): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `${card(971, 1, para("brisk", BLACK, 1400) + para("two wicks", TX2))}${card(972, 4, para("grand", BLACK) + para("nine wicks", BLACK))}</p:spTree>`,
      ),
  );

const WORDS = / · words [^·:]+? on \w+/u;

it("takes a two-colour card's shown colours back unchanged, and refuses them on a one-colour card saying what it takes", async () => {
  const file = written("wick tiles.pptx", cardsOn(generatedDeck("briefing.6")));
  expect((await ao("open", file)).exit).toBe(0);
  let shown = "";
  edit(file, 1, /\} rounded rectangle · x 1\.00 /u, (l) => {
    shown = WORDS.exec(l)?.[0] ?? "";
    return l;
  });
  expect(shown).toMatch(/^ · words (?:000000, tx2|tx2, 000000) on lt2$/u);
  const ink = shown.slice(" · words ".length, -" on lt2".length);
  edit(file, 1, /\} rounded rectangle · x 4\.00 /u, (l) => l.replace(WORDS, shown));
  const saved = (await ao("save", file)).text;
  expect(saved).not.toMatch(/is no colour/u);
  expect(saved).toContain(
    `"${ink}" is the colours of words that have several, as ao shows them; a save gives a piece's words one colour: write one, as \`words ${ink.split(", ")[0] ?? ""} on lt2\``,
  );
  edit(file, 1, /\} rounded rectangle · x 4\.00 /u, (l) => l.replace(WORDS, " · words 000000 on lt2"));
  edit(file, 1, /\} two wicks$/u, (l) => l.replace("two wicks", "three wicks"));
  const again = (await ao("save", file)).text;
  expect(again).toMatch(/^Saved wick tiles\.pptx: 1 change written\.$/mu);
});

it("refuses a two-size card's shown sizes on a one-size card saying what it takes", async () => {
  const file = written("wick tiles.pptx", cardsOn(generatedDeck("briefing.6")));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, /\} rounded rectangle · x 4\.00 /u, (l) => l.replace(/ · text 16 pt/u, " · text 14–16 pt"));
  const saved = (await ao("save", file)).text;
  expect(saved).not.toMatch(/is no text size/u);
  expect(saved).toContain(
    '"text 14–16 pt" is the sizes of words that have several, as ao shows them; a save gives a piece\'s words one size: write one, as `text 24 pt`',
  );
});
