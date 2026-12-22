// New lines of a slide's file by the words people write them with, and not the folder's own: a picture as `image` or in
// Markdown, a text box as `textbox`, a shape as `rect` or with its name in quotes, an icon by its name, SVG with no
// `drawing` line over it, and a group's pieces under the group's line. Each goes in with the save, on a new slide and on
// one that stands.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function opened(): Promise<string> {
  const file = written("Osier.pptx", smallDeck("Osier", [{ layout: "Title Only", pieces: [titleOf("Willow to basket")] }]));
  writeFileSync(join(dirname(file), "osier bed.png"), framedSquarePng(80, 20, 60));
  await ao("open", file);
  return file;
}

const NAMED = / picture "osier bed\.png" · x 1\.00 y 2\.00 [^{]* {2}alt: The osier bed/u;
const CROPPED = / picture "osier bed\.png" · x 1\.00 y 2\.00 w 2\.00 h 3\.00 · crop left [^{]* {2}alt: The osier bed/u;
const LINES: readonly (readonly [string, RegExp])[] = [
  ["image · x 1.00 y 2.00 w 2.00 h 2.00: osier bed.png\n  alt: The osier bed", / picture "[^"]*" · x 1\.00 y 2\.00 w 2\.00 h 2\.00/u],
  ['photo "Bed" · x 1.00 y 2.00 w 2.00 h 2.00: osier bed.png\n  alt: The osier bed', / picture "[^"]*" · x 1\.00 /u],
  ["![The osier bed](osier bed.png) · x 1.00 y 2.00 w 2.00 h 2.00", / picture "[^"]*" · x 1\.00 [^{]* {2}alt: The osier bed/u],
  ["picture: osier bed.png · x 1.00 y 2.00 w 2.00 h 3.00 · crop to fill\n  alt: The osier bed", CROPPED],
  ["picture · x 1.00 y 2.00 w 2.00 h 3.00: osier bed.png · crop to fill\n  alt: The osier bed", CROPPED],
  ['picture · x 1.00 y 2.00 w 2.00 h 3.00: osier bed.png · crop to fill · alt "The osier bed"', CROPPED],
  ["picture · osier bed.png · x 1.00 y 2.00 w 2.00 h 3.00 · crop to fill\n  alt: The osier bed", CROPPED],
  ['photo: "osier bed.png" · crop to fill · x 1.00 y 2.00 w 2.00 h 3.00: The osier bed', CROPPED],
  ["Image: osier bed.png x 1.00 y 2.00 w 2.00 h 2.00\n  alt: The osier bed", NAMED],
  ['picture "osier bed.png" · x 1.00 y 2.00 w 2.00 h 2.00\n  alt: The osier bed', NAMED],
  ["textbox · x 1.00 y 2.00 w 4.00 h 0.50: Cut in winter", / text box · x 1\.00 y 2\.00 w 4\.00 [^\n]*: Cut in winter/u],
  ["Text box · x 1.00 y 2.00 w 4.00 h 0.50: Cut in winter", / text box · x 1\.00 y 2\.00 w 4\.00 [^\n]*: Cut in winter/u],
  ['rect "Panel" · x 1.00 y 2.00 w 4.00 h 1.00 · fill accent2: Soak', / rectangle · x 1\.00 y 2\.00 w 4\.00 h 1\.00 [^\n]*accent2[^\n]*: Soak/u],
  ["shape rounded rectangle · x 1.00 y 2.00 w 4.00 h 1.00: Soak", / rounded rectangle · x 1\.00 [^\n]*: Soak/u],
  ["box · x 1.00 y 2.00 w 4.00 h 1.00: Soak", / rectangle · x 1\.00 [^\n]*: Soak/u],
  ['icon "leaf" · x 1.00 y 2.00 w 1.00 h 1.00 · accent2', / group "leaf" · x 1\.\d\d y 2\.\d\d /u],
  ['<svg viewBox="0 0 144 72" width="144" height="72">\n<rect x="0" y="0" width="60" height="60" fill="accent1"/>\n<circle cx="110" cy="30" r="30" fill="accent2"/>\n</svg>', / oval · x /u],
  ['group "Steps" · x 1.00 y 2.00 w 4.00 h 1.00\n  oval · x 1.00 y 2.00 w 1.00 h 1.00: 1\n  text box · x 2.20 y 2.20 w 2.80 h 0.50: Cut in winter', / oval · x 1\.00 [^\n]*: 1\n[^{]*(?:\{[^{]*)?\{\w+\} text box · x 2\.20 [^\n]*: Cut in winter/u],
];

it.each(LINES)("takes %s", async (line, shown) => {
  const file = await opened();
  pieceAdded(file, 1, line);
  const stands = await ao("save", file);
  expect(stands.text).not.toMatch(/not written|Not written/u);
  expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(shown);
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Weaving\n${line}\n`);
  const added = await ao("save", file);
  expect(added.text).not.toMatch(/not written|Not written/u);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(shown);
});

it("takes a picture's facts after its file's name in another picture's place, and on a slide's background", async () => {
  const file = await opened();
  writeFileSync(join(dirname(file), "peeled rods.png"), framedSquarePng(80, 10, 70));
  pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 2.00 h 2.00: osier bed.png\n  alt: The osier bed");
  await ao("save", file);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(#.*)$/mu, "$1 · background osier bed.png · crop to fill").replace(/(picture "osier bed\.png" · x 1\.00 y 2\.00 w 2\.00) h 2\.00.*$/mu, "$1 h 3.00: peeled rods.png · crop to fill"));
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  const slide = readFileSync(slidePath(file, 1), "utf8");
  expect(slide).toMatch(/^# .* · background picture image\d\.png$/mu);
  expect(slide).toMatch(/ picture "peeled rods\.png" · x 1\.00 y 2\.00 w 2\.00 h 3\.00 · crop left /u);
});

it("takes such words for the file's name where a file has them in it", async () => {
  const file = await opened();
  writeFileSync(join(dirname(file), "rods.png · crop 2.png"), framedSquarePng(80, 10, 70));
  pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 2.00 h 2.00: rods.png · crop 2.png\n  alt: Peeled rods");
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  expect(saved.exit).toBe(0);
});

it("leaves words of a list alone that start with such a name and give no box", async () => {
  const file = await opened();
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), '# slide · layout "Title and Content"\ntitle: Weaving\ncontent:\nPhoto: the osier bed in May\nBox: sent on Monday\n');
  expect((await ao("save", file)).exit).toBe(0);
  const slide = readFileSync(slidePath(file, 2), "utf8");
  expect(slide).toContain("Photo: the osier bed in May");
  expect(slide).toContain("Box: sent on Monday");
});

const CAULDRON = "rectangle · x 1.00 y 2.00 w 2.50 h 1.00: Soak in\nrectangle · x 5.00 y 2.00 w 2.50 h 1.00: Strip to white\nrectangle · x 9.00 y 2.00 w 2.50 h 1.00: Weave";

it("glues an arrow to the pieces its line names by their words with no quotes round them", async () => {
  const file = await opened();
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Weaving\n${CAULDRON}\narrow from Soak in to Strip to white: Yes\nline from Strip to white right to Weave left · dashed\n`);
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  const slide = readFileSync(slidePath(file, 2), "utf8");
  const [soak, strip, weave] = ["Soak in", "Strip to white", "Weave"].map((w) => new RegExp(`(\\{\\w+\\}) rectangle [^\\n]*: ${w}$`, "mu").exec(slide)?.[1]);
  expect(slide).toContain(` arrow from ${soak} right to ${strip} left `);
  expect(slide).toMatch(/ line from [^\n]* · dashed/u);
  expect(slide).toContain(` line from ${strip} right to ${weave} left `);
});

it("says which name of an arrow's line no piece holds", async () => {
  const file = await opened();
  pieceAdded(file, 1, `${CAULDRON}\narrow from Soak in to Wave`);
  expect((await ao("save", file)).text).toMatch(/no piece of this slide holds the words "Wave"/u);
});
