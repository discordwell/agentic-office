// A picture's crop on its line, `crop left 10% bottom 12.5%`, what is cut off its image in parts of a hundred of it:
// shown, kept when the picture is sized, and set by a save where it is typed, on a picture there and on a new one; and
// the crop that a stretched picture's ⚑ names, which draws it at its image's proportions in the box it has.
import { rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PICTURE = /^\{[a-z0-9]+\} picture /u;

/** A deck whose slide 1 takes pictures of `quay.png`, 120 by 80 pixels, `line` the first. */
async function deck(line: string): Promise<string> {
  const file = written("Quay.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(dirname(file), "quay.png"), bandPng(120, 80, 40, 100));
  pieceAdded(file, 1, `${line}: quay.png\n  alt: The quay at low water`);
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  return file;
}
const crop = (file: string): string => /<a:srcRect[^>]*>/u.exec(deckPart(file, "/ppt/slides/slide1.xml"))?.[0] ?? "";
const typed = (file: string, find: RegExp | string, to: string): void => edit(file, 1, PICTURE, (l) => l.replace(find, to));
const shown = async (file: string): Promise<string> => (await reread(file, 1)).split("\n").find((l) => PICTURE.test(l)) ?? "";

it("puts a new picture in its whole box where its line says crop to fill, and by the part of it shown where it names sides", async () => {
  const filled = await deck("picture · x 2.00 y 2.20 w 3.00 h 3.00 · crop to fill");
  expect(crop(filled)).toBe('<a:srcRect l="16667" r="16667"/>');
  expect(await shown(filled)).toMatch(/ · x 2\.00 y 2\.20 w 3\.00 h 3\.00 · crop left 16\.7% right 16\.7%$/u);

  const half = await deck("picture · x 2.00 y 2.20 w 3.00 h 3.00 · crop: 0 0 50 0");
  expect(crop(half)).toBe('<a:srcRect r="50000"/>');
  expect(await shown(half)).toMatch(/ w 2\.25 h 3\.00 · crop right 50%$/u);
});

it("crops a picture as its line says, in the box the line has, and draws it whole again", async () => {
  const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 2.00");
  typed(file, /w 3\.00 h 2\.00/u, "w 2.40 h 2.00 · crop left 15% right 5%");
  const cut = await ao("save", file);
  expect(cut.text).toMatch(/\} cropped: left 15% right 5%$/mu);
  expect(crop(file)).toBe('<a:srcRect l="15000" r="5000"/>');
  expect(await shown(file)).toMatch(/ w 2\.40 h 2\.00 · crop left 15% right 5%$/u);
  expect(await reread(file, 1)).not.toContain("stretched");

  typed(file, /crop .*$/u, "crop 0 25 0 25");
  await ao("save", file);
  expect(crop(file)).toBe('<a:srcRect t="25000" b="25000"/>');
  typed(file, /crop .*$/u, "no crop");
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  expect(crop(file)).toBe("");
  expect(await reread(file, 1)).not.toMatch(/stretched|crop/u);
});

it("keeps the crop of a picture that is sized or whose line is typed again without it", async () => {
  const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 3.00 · crop to fill");
  typed(file, /w 3\.00 h 3\.00 · crop .*$/u, "w 2.00 h 3.00");
  expect((await ao("save", file)).text).toMatch(/\} sized to w 2\.00 and h 2\.00 with it/u);
  expect(crop(file)).toBe('<a:srcRect l="16667" r="16667"/>');
});

it("names the crop that draws a stretched picture at its image's proportions, which a save then takes", async () => {
  const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 2.00");
  typed(file, /w 3\.00 h 2\.00/u, "w 4.50 h 1.50");
  await ao("save", file);
  const said = /⚑ stretched [\d.]+ times wide against its image: write `(crop [^`]+)` on its line/u.exec(await reread(file, 1))?.[1] ?? "";
  expect(said).toMatch(/^crop top [\d.]+% bottom [\d.]+%$/u);
  expect(await reread(file, 1)).toContain("to cut off what is too much, or `w 2.25` to keep all of it");
  typed(file, /$/u, ` · ${said}`);
  await ao("save", file);
  expect(await reread(file, 1)).not.toContain("stretched");
  expect(await shown(file)).toContain(said);
});

it("says how a crop is written where a line's is in no such form", async () => {
  const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 2.00");
  typed(file, /$/u, " · crop a little");
  expect((await ao("save", file)).text).toMatch(/not written: "crop a little" is no crop a save writes: .*`crop left 10% right 5%`.*`crop to fill`/iu);
});

it("takes no crop for a figure of the deck's, whose decimals a save compares", async () => {
  const file = await deck("picture · x 2.00 y 2.20 w 3.00 h 2.00");
  edit(file, 1, / title · /u, (l) => `${l.replace(/:$/u, "")}: Boats moored, 64%`);
  await ao("save", file);
  typed(file, / h 2\.00/u, " h 2.00 · crop left 12.5%");
  expect((await ao("save", file)).text).not.toContain("decimal place");
  edit(file, 1, /Boats moored/u, (l) => l.replace("64%", "64.5%"));
  expect((await ao("save", file)).text).toContain('"64.5%" replaces "64%"');
});
