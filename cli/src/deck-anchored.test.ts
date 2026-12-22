// Where a piece's words stand in its height is a fact of its line, `anchored middle`, as people write it too: `middle`,
// `anchor bottom`, `vertically centered`. A save writes it on a new text box, shape and placeholder and on ones that
// stand, and a line shows it where it is not the usual place: a text box's top, a shape's middle, or its layout's.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function opened(): Promise<string> {
  const file = written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Title and Content", pieces: [titleOf("Firing the kiln"), contentOf(["Stack it at noon"]), boxOf("Note", 6, "Open it on the third day")] }]));
  await ao("open", file);
  return file;
}

/** The a:bodyPr of the shape that holds these words. */
const bodyOf = (file: string, n: number, words: string): string => {
  const shapes = deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:sp>.*?<\/p:sp>/gsu) ?? [];
  return /<a:bodyPr\b[^>]*>/u.exec(shapes.find((s) => s.includes(`>${words}<`)) ?? "")?.[0] ?? "";
};
const shownOf = (text: string, words: string): string => text.split("\n").find((l) => l.endsWith(`: ${words}`)) ?? "";

const NEW: readonly (readonly [string, string, string])[] = [
  ["text box · x 1.00 y 2.00 w 4.00 h 1.00 · anchored middle: Dry clay", "ctr", "anchored middle"],
  ["text box · x 1.00 y 2.00 w 4.00 h 1.00 · anchor bottom: Dry clay", "b", "anchored bottom"],
  ["text box · x 1.00 y 2.00 w 4.00 h 1.00 · fill E7E6E6 · middle · centered: Dry clay", "ctr", "anchored middle"],
  ["rectangle · x 1.00 y 2.00 w 4.00 h 1.00 · anchored top: Dry clay", "t", "anchored top"],
  ["rectangle · x 1.00 y 2.00 w 4.00 h 1.00 · vertically centered: Dry clay", "ctr", ""],
];
it.each(NEW)("draws the words of %s there", async (line, anchor, shown) => {
  const file = await opened();
  pieceAdded(file, 1, line);
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Drying\n${line}\n`);
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  for (const n of [1, 2]) {
    expect(bodyOf(file, n, "Dry clay")).toContain(` anchor="${anchor}"`);
    const l = shownOf(await reread(file, n), "Dry clay");
    expect(l).toContain(" h 1.00 ");
    expect(/anchored \w+/u.exec(l)?.[0] ?? "").toBe(shown);
  }
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("moves the words of a text box and a placeholder that stand, and shows neither where it is the usual place", async () => {
  const file = await opened();
  expect(readFileSync(slidePath(file, 1), "utf8")).not.toContain("anchored");
  edit(file, 1, /: Open it on the third day$/u, (l) => l.replace(/: Open/u, " · vertical-align: middle: Open"));
  edit(file, 1, /: Stack it at noon$/u, (l) => l.replace(/: Stack/u, " · anchored bottom: Stack"));
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  expect(bodyOf(file, 1, "Open it on the third day")).toContain(' anchor="ctr"');
  expect(bodyOf(file, 1, "Stack it at noon")).toContain(' anchor="b"');
  const slide = await reread(file, 1);
  expect(shownOf(slide, "Open it on the third day")).toContain(" · anchored middle");
  expect(shownOf(slide, "Stack it at noon")).toContain(" · anchored bottom");
  edit(file, 1, /: Open it on the third day$/u, (l) => l.replace("anchored middle", "anchored top"));
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  expect(shownOf(await reread(file, 1), "Open it on the third day")).not.toContain("anchored");
});

it("sets the words of a new placeholder there", async () => {
  const file = await opened();
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), '# slide · layout "Title and Content"\ntitle · anchored top: Drying\ncontent · anchored middle: Turn it twice\n');
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  expect(bodyOf(file, 2, "Drying")).toContain(' anchor="t"');
  expect(bodyOf(file, 2, "Turn it twice")).toContain(' anchor="ctr"');
});

it("writes the words of a new outlined box on a dark slide in what reads there", async () => {
  const file = await opened();
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), '# slide · layout "Title Only" · background 0C2340\ntitle · words FFFFFF: Night firing\ntext box · x 1.00 y 2.00 w 4.00 h 1.00 · outline 1 pt FFFFFF · anchored middle: Watch the cone\n');
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  const run = /<a:rPr\b(?:(?!<a:rPr\b).)*?<a:t>Watch the cone/su.exec(deckPart(file, "/ppt/slides/slide2.xml"))?.[0] ?? "";
  expect(run).toContain('<a:schemeClr val="bg1"/>');
});
