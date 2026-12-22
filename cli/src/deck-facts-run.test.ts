// The facts of a slide's piece typed on its line with commas or spaces alone between them, `text 24 pt bold`, or in other
// words than the folder's, `size 24`, are read as if ` · ` parted them, said once a save; bold and italic there are the
// marks of its words, and a word that is no fact is left out by name with the rest written.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { box, withShapes } from "./testing/planted-deck.ts";

afterEach(removeCopies);

const PARA = '<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Oysters at low water</a:t></a:r></a:p>';
const NOTE = /text box · x 1\.00 y 3\.00/u;

/** What a save makes of the box's line with `facts` put on it. */
async function boxWith(facts: string) {
  const file = await withShapes(box(41, 3, 1, PARA));
  edit(file, 2, NOTE, (l) => l.replace(/: (?=Oysters)/u, ` · ${facts}: `));
  const out = await ao("save", file);
  const text = await reread(file, 2);
  let xml = "";
  partsRewritten(
    new Uint8Array(readFileSync(file)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (x) => `${(xml = x)} `,
  );
  return { ...out, xml, line: text.split("\n").find((l) => l.includes("text box · x 1.00 y 3.00")) ?? "" };
}

describe("facts with no dots between them", () => {
  it.each([
    ["text 24 pt bold", ["· text 24 pt", "**Oysters at low water**"], "text 24 pt · bold"],
    ["bold size 24", ["· text 24 pt", "**Oysters at low water**"], "bold · text 24 pt"],
    ["centered, 24 pt", ["· text 24 pt", "· centered"], "centered · text 24 pt"],
    ["fill DDEBF7 line 1F4E79 1 pt", ["on DDEBF7"], "fill DDEBF7 · outline 1 pt 1F4E79"],
    ["yellow fill, dark red text", ["words 8B0000 on FFFF00"], "fill FFFF00 · words 8B0000"],
    ["align center, background navy, white text", ["· centered", "words lt1 on 000080"], "centered · fill 000080 · words FFFFFF"],
    ["bold space after 6 pt", ["· 6 pt after", "**Oysters at low water**"], "bold · 6 pt after"],
    ["Georgia 24 pt", ["· font Georgia", "· text 24 pt"], "font Georgia · text 24 pt"],
    ["color 1F4E79 and italic", ["words 1F4E79 on F4EBDD", "*Oysters at low water*"], "words 1F4E79 · italic"],
  ])("`%s` are each written, and the save says how it read them", async (typed, holds, read) => {
    const { exit, text, line } = await boxWith(typed);
    expect(exit, text).toBe(0);
    for (const is of holds) expect(line).toContain(is);
    expect(text).toContain(`\`${typed}\` is read as \`${read}\``);
  });

  it("a line's colour and weight are the box's outline", async () => {
    const { exit, text, xml } = await boxWith("fill DDEBF7 line 1F4E79 1 pt");
    expect(exit, text).toBe(0);
    expect(xml).toMatch(/<a:ln w="12700"[^>]*><a:solidFill><a:srgbClr val="1F4E79"\/>/u);
  });

  it("where the words stand is one of them, in any of its words", async () => {
    const { exit, text, line, xml } = await boxWith("bold vertically centered size 24");
    expect(exit, text).toBe(0);
    expect(line).toContain("· text 24 pt");
    expect(xml).toMatch(/<a:bodyPr\b[^>]* anchor="ctr"/u);
    expect(xml).not.toContain('algn="ctr"');
  });

  it("bold alone is its words' own", async () => {
    const { exit, text, line } = await boxWith("bold");
    expect(exit, text).toBe(0);
    expect(line).toContain("**Oysters at low water**");
  });

  it("a word that is no fact is named, and the rest written", async () => {
    const { exit, text, line } = await boxWith("fill DDEBF7 sparkly bold");
    expect(exit).toBe(1);
    expect(text).toContain('"sparkly" is no fact a save writes');
    expect(line).toContain("DDEBF7");
    expect(line).toContain("**Oysters at low water**");
  });

  it("a figure after a word that is no fact is that word's, and no size of the words", async () => {
    const { exit, text, line } = await boxWith("bold glow 3 pt centered");
    expect(exit).toBe(1);
    expect(text).toContain("glow 3 pt");
    expect(line).not.toContain("text 3 pt");
  });

  it("are said once, whatever the number of lines", async () => {
    const file = await withShapes(box(41, 3, 1, PARA) + box(42, 5, 1, PARA));
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/: (?=Oysters)/gu, " · bold size 24: "));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text.match(/is read as `bold · text 24 pt`/gu)).toHaveLength(1);
    expect(text).toContain("and one other line is read so");
  });

  it("on a new box's line are its own, each line of its words bold", async () => {
    const file = await withShapes(box(41, 1.8, 0.8, PARA));
    pieceAdded(file, 2, "text box · x 1.00 y 3.00 w 5.00 h 1.50 bold size 24\n  Oysters\n  Mussels");
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    const laid = await reread(file, 2);
    expect(laid).toMatch(/text box · x 1\.00 y 3\.00 w 5\.00 h 1\.50 .*text 24 pt/u);
    expect(laid).toMatch(/\*\*Oysters\*\*[^]*\*\*Mussels\*\*/u);
  });
});

it("a fact at the end of a line with no words, before its colon, is that fact", async () => {
  const file = await withShapes(box(41, 1.8, 0.8, PARA));
  pieceAdded(file, 2, "text box · x 1.00 y 3.00 w 5.00 h 1.50 · 6 pt after:\n  Oysters\n  Mussels");
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).not.toContain("is read as");
  const laid = await reread(file, 2);
  expect(laid).toMatch(/text box · x 1\.00 y 3\.00 w 5\.00 h 1\.50 .*· 6 pt after/u);
  expect(laid).not.toContain("text 6 pt");
});

it("words with a dot in them stay words", async () => {
  const file = await withShapes(box(41, 3, 1, PARA));
  edit(file, 2, NOTE, (l) => l.replace("Oysters at low water", "Oysters · bold size 24"));
  const out = await ao("save", file);
  expect(out.exit, out.text).toBe(0);
  expect(await reread(file, 2)).toContain("Oysters · bold size 24");
});

it("the language a line shows is left off a new box typed as that line, and the box is made", async () => {
  const file = await withShapes(box(41, 1.8, 0.8, PARA));
  pieceAdded(file, 2, "text box · x 1.00 y 3.00 w 5.00 h 0.60 · fits · text 18 pt · language fr-FR: Mussels on ropes");
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toContain("`language fr-FR` is left off a new piece's line");
  expect(await reread(file, 2)).toMatch(/text box · x 1\.00 y 3\.00 .*text 18 pt.*Mussels on ropes/u);
});
