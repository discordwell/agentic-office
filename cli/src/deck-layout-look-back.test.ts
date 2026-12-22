// A placeholder's own text size or typeface goes where its line's fact is deleted, and its layout's shows again: the
// runs', the paragraph ends' and the shape's list style's. A size typed that is the layout's own is taken, and the
// line then states none; the receipt says which size holds. A free text box has no layout to give it a size.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const GEORGIA = { font: "Georgia" };
const lines = ["Tails go on last", "Two spools tangle at once"];

/** Slide 1: a title of 24 pt; slide 2: a content of 15 pt in Georgia; slide 3: a text box so. */
const deck = (): Uint8Array =>
  smallDeck("Kite notes", [
    { layout: "Title Only", pieces: [titleOf("Kite notes", { size: 24 })] },
    { layout: "Title and Content", pieces: [titleOf("Spools"), contentOf(lines, { size: 15, ...GEORGIA })] },
    { layout: "Title Only", pieces: [titleOf("Knots"), boxOf("Note 2", 2, "Fly at dusk", { size: 15, ...GEORGIA })] },
  ]);

/** The first line of slide `n` that `find` matches, rewritten by `to`, saved and read back in a copy opened anew. */
async function after(bytes: Uint8Array, n: number, find: RegExp, to: (line: string) => string) {
  const file = written("kite notes.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, n, find, (l) => {
    expect(to(l)).not.toBe(l);
    return to(l);
  });
  const said = await ao("save", file);
  return { ...said, file, line: (await reread(file, n)).split("\n").find((l) => find.test(l)) ?? "" };
}
const less = (fact: RegExp) => (l: string): string => l.replace(fact, "");
const SIZE = / · text \d+ pt/u;
const FONT = / · font Georgia(?: \([^)]*\))?/u;
const TITLE = /^\{\w+\} title /u;
const CONTENT = /^\{\w+\} content /u;
const NOTE = /^\{\w+\} text box .*Fly at dusk/u;

describe("a placeholder's own look taken off its line gives its layout's back", () => {
  it("a size, saying the layout's", async () => {
    const { exit, text, file, line } = await after(deck(), 2, CONTENT, less(SIZE));
    expect(text).toMatch(/\} text 15 pt taken off: its layout's \d+ pt holds now/u);
    expect(exit).toBe(0);
    expect(line).not.toMatch(SIZE);
    expect(line).toMatch(FONT);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).not.toMatch(/ sz="1500"/u);
  });

  it("a typeface, on every script its runs name it for", async () => {
    const complex = partsRewritten(
      deck(),
      (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
      (xml) => xml.replaceAll(/(<a:latin typeface="Georgia"\/>)/gu, '$1<a:cs typeface="Georgia"/>'),
    );
    const { exit, text, file, line } = await after(complex, 2, CONTENT, less(FONT));
    expect(text).toMatch(/font Georgia taken off: the font the deck gives it holds now/u);
    expect(exit).toBe(0);
    expect(line).not.toMatch(FONT);
    expect(line).toMatch(SIZE);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).not.toContain("Georgia");
  });

  it("a size and a typeface in one save", async () => {
    const { exit, line } = await after(deck(), 2, CONTENT, (l) => less(FONT)(less(SIZE)(l)));
    expect(exit).toBe(0);
    expect(line).not.toMatch(SIZE);
    expect(line).not.toMatch(FONT);
  });

  it("a size so large that its words overflow, with the ⚑ line under it, as one change and none left out", async () => {
    const file = written("kite notes.pptx", deck());
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 2, CONTENT, (l) => l.replace(SIZE, " · text 96 pt"));
    expect((await ao("save", file)).text).toMatch(/⚑ (?:may overflow|overflows) by /u);
    const path = slidePath(file, 2);
    const flagged = readFileSync(path, "utf8");
    const plain = flagged.replace(/^ *⚑ (?:may overflow|overflows) .*\n/mu, "").replace(" · text 96 pt", "");
    expect(plain.split("\n").length).toBe(flagged.split("\n").length - 1);
    writeFileSync(path, plain);
    const { exit, text } = await ao("save", file);
    expect(text).toMatch(/^Saved kite notes\.pptx: 1 change written\.$/mu);
    expect(text).not.toContain("stays text");
    expect(exit).toBe(0);
    expect(await reread(file, 2)).not.toContain("text 96 pt");
  });

  it("a size its own list style gives too", async () => {
    const listed = partsRewritten(
      deck(),
      (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
      (xml) =>
        xml.replaceAll("<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr><a:defRPr sz="1500"/></a:lvl1pPr></a:lstStyle>'),
    );
    const { exit, file } = await after(listed, 2, CONTENT, less(SIZE));
    expect(exit).toBe(0);
    expect(deckPart(file, "/ppt/slides/slide2.xml").split("Tails go")[0]).not.toMatch(/name="Content 2"[^]*sz="1500"/u);
  });
});

describe("a text box, which no layout gives a size", () => {
  it("loses its own typeface with the fact", async () => {
    const { exit, line } = await after(deck(), 3, NOTE, less(FONT));
    expect(exit).toBe(0);
    expect(line).not.toMatch(FONT);
  });

  it("keeps its size, which the receipt says", async () => {
    const { exit, text, line } = await after(deck(), 3, NOTE, less(SIZE));
    expect(text).toMatch(/stays text 15 pt: a deleted size sets none/u);
    expect(exit).toBe(1);
    expect(line).toMatch(SIZE);
  });
});

it("takes the layout's own size typed on a title, whose line then states none", async () => {
  const given = Number(/its layout's (\d+) pt/u.exec((await after(deck(), 1, TITLE, less(SIZE))).text)?.[1]);
  const { exit, text, line } = await after(deck(), 1, TITLE, (l) => l.replace(SIZE, ` · text ${given} pt`));
  expect(text).toContain(`text set to ${given} pt, the size its layout gives it, so its line states none`);
  expect(exit).toBe(0);
  expect(line).not.toMatch(SIZE);
});
