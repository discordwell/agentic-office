// A background set on a slide, new or standing: the words of its title, text and slide number that state no colour and
// could not be read on it are written in the colour that reads there, which one line of the receipt says. A colour
// somebody typed stays, with its ⚑; the next background, or none, takes the save's own off again.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { box } from "@agentic-office/bench/generator/pptx";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const FAINT = /hard to read|hardly read/u;
const place = (file: string, n: number, type: string): string =>
  (deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:sp>.*?<\/p:sp>/gsu) ?? []).find((s) => s.includes(`type="${type}"`)) ?? "";
const BG1 = '<a:schemeClr val="bg1"/>';
const ground = (file: string, n: number, words: string): void => edit(file, n, /^# /u, (l) => `${l.replace(/ · background .*$/u, "")}${words}`);

async function made(): Promise<string> {
  const file = join(dirname(written("Seed.txt", new Uint8Array())), "Kiln.pptx");
  await ao("new", file);
  return file;
}

it("writes a new dark slide's title, text and number in the colour that reads on it, and a light one's as its layout has them", async () => {
  const file = await made();
  const slide = (name: string, head: string): void =>
    writeFileSync(join(`${file}.ao`, "slides", name), `# slide · layout "Title and Content"${head}\ntitle: Firing the kiln\nbody:\n- Stack it at noon\n  - Bone dry first\n`);
  slide("02.md", " · background 14304A");
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(FAINT);
  expect(saved.text).toMatch(/background set to 14304A\n {2}its title, content and slide number, which state no colour, are written in bg1, which reads on it\n/u);
  const dark = await reread(file, 2);
  expect(dark).not.toMatch(FAINT);
  for (const type of ["title", "sldNum"]) expect(place(file, 2, type)).toContain(BG1);
  // The next slide of the layout carries the number of the one before it.
  slide("03.md", "");
  const next = await ao("save", file);
  expect(next.text).not.toMatch(FAINT);
  for (const type of ["title", "sldNum"]) expect(place(file, 3, type)).not.toContain(BG1);
  expect(await reread(file, 3)).not.toMatch(FAINT);
});

const standing = async (): Promise<string> => {
  const file = written(
    "Kiln.pptx",
    smallDeck("Kiln", [
      { layout: "Title and Content", pieces: [titleOf("Firing the kiln"), contentOf(["Stack it at noon"])] },
      { layout: "Title and Content", pieces: [titleOf("Dry clay", { color: { rgb: "14304A" } }), contentOf(["Open it on the third day"])] },
      { layout: "Title and Content", pieces: [{ kind: "shape", name: "Card", geom: "rect", box: box(0, 0, 13.33, 1.7), fill: { slot: "lt2" } }, titleOf("Glaze"), contentOf(["Two coats"])] },
    ]),
  );
  await ao("open", file);
  return file;
};

it("does it on a slide that stands, and takes it off again on a light background or none", async () => {
  const file = await standing();
  const was = place(file, 1, "title");
  for (const [light, says] of [[" · background FFF8E7", /background set to FFF8E7\n {2}its title and content are in their layout's colours again\n/u], ["", /background taken off.*\n {2}its title and content are in their layout's colours again\n/u]] as const) {
    ground(file, 1, " · background 14304A");
    const dark = await ao("save", file);
    expect(dark.text).toMatch(/background set to 14304A\n {2}its title and content, which state no colour, are written in bg1, which reads on it\n/u);
    expect(dark.text).not.toMatch(FAINT);
    expect(place(file, 1, "title")).toContain(BG1);
    ground(file, 1, light);
    const back = await ao("save", file);
    expect(back.text).toMatch(says);
    expect(place(file, 1, "title")).not.toContain("solidFill");
    expect(await reread(file, 1)).not.toMatch(FAINT);
  }
  expect(was).not.toContain("solidFill");
});

it("leaves a colour somebody typed, with its ⚑, and words that stand on a card", async () => {
  const file = await standing();
  ground(file, 2, " · background 14304A");
  ground(file, 3, " · background 14304A");
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/slide \{\w+\}'s background set to 14304A\n {2}its content, which states no colour, is written in bg1, which reads on it\n/u);
  expect(place(file, 2, "title")).not.toContain(BG1);
  expect(place(file, 3, "title")).not.toContain(BG1);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} title · .*: Dry clay\n {2}⚑ .*(?:hard to|hardly) read/u);
  expect(readFileSync(slidePath(file, 3), "utf8")).not.toMatch(FAINT);
});
