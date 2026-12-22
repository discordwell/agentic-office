// The facts of a piece typed with commas or spaces alone between them are each written, and the save says once how it
// read them.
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
    ["bold space after 6 pt", ["· 6 pt after", "**Oysters at low water**"], "bold · 6 pt after"],
  ])("`%s` are each written, and the save says how it read them", async (typed, holds, read) => {
    const { exit, text, line } = await boxWith(typed);
    expect(exit, text).toBe(0);
    for (const is of holds) expect(line).toContain(is);
    expect(text).toContain(`\`${typed}\` is read as \`${read}\``);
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

it("the language a line shows is left off a new box typed as that line, and the box is made", async () => {
  const file = await withShapes(box(41, 1.8, 0.8, PARA));
  pieceAdded(file, 2, "text box · x 1.00 y 3.00 w 5.00 h 0.60 · fits · text 18 pt · language fr-FR: Mussels on ropes");
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toContain("`language fr-FR` is left off a new piece's line");
  expect(await reread(file, 2)).toMatch(/text box · x 1\.00 y 3\.00 .*text 18 pt.*Mussels on ropes/u);
});
