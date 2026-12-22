// The advice on a slide that stands empty is for one the save made or left emptier. A box of a standing slide moved a
// little leaves the slide as full as it was, so the save says nothing of its space.
import { readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const BOX = "text box · x 1.00 y 2.00 w 6.00 h 1.60: Planted in the south field↵Pruned in the first week of March↵Picked by the end of October";

const UNDER = "text box · x 1.00 y 4.20 w 6.00 h 0.50: Sold at the gate";

/** A deck opened as another program left it, whose second slide holds two boxes of words over an empty lower half. */
async function standing(): Promise<string> {
  const { file } = await newDeck(`# slide · layout "Title Only"\ntitle: Quince trees\n${BOX}\n${UNDER}`);
  const old = written("Orchard.pptx", readFileSync(file));
  expect((await ao("open", old)).exit).toBe(0);
  return old;
}

const EMPTY = /no ink (?:above|below|between|in its content area)|content ends|of the slide is empty/u;
const said = (file: string, receipt: string): boolean =>
  receipt.split("\n").some((l) => l.includes(basename(slidePath(file, 2))) && EMPTY.test(l));

const EDITS = [
  ["moved a little to the side", (l: string) => l.replace(" x 1.00 ", " x 1.20 "), false],
  ["moved a little down", (l: string) => l.replace(" y 2.00 ", " y 2.10 "), false],
  ["given a box beside it", (l: string) => `text box · x 7.50 y 2.00 w 4.00 h 0.50: Sold by the crate\n${l}`, false],
  ["moved to the foot of the page", (l: string) => l.replace(" y 2.00 ", " y 5.00 "), true],
] as const;

describe("a standing slide with boxes over an empty lower half", () => {
  it.each(EDITS)("%s: is named as empty where the save left it emptier, or empty elsewhere", async (_, to, named) => {
    const file = await standing();
    edit(file, 2, /^\{[a-z0-9]+\} text box\b/u, to);
    const s = await ao("save", file);
    expect(s.text).toContain("1 change written");
    expect(said(file, s.text), s.text).toBe(named);
  });

  it("is named as empty when the box under the first is deleted", async () => {
    const file = await standing();
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    writeFileSync(path, lines.filter((l) => !/Sold at the gate/u.test(l) && !/ y 4\.20 /u.test(l)).join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(said(file, s.text), s.text).toBe(true);
  });
});

describe("a new slide that waits for a piece copied from another", () => {
  it("is named as empty in the save that makes it, though the piece comes after the slide", async () => {
    const file = await standing();
    const [head, ...lines] = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = lines.findIndex((l) => / y 4\.20 /u.test(l));
    const drawn = ["table · x 1.00 y 1.80 w 6.00 h 0.80:", "  | Row | Trees |", "  | South | 4 |"];
    writeFileSync(slidePath(file, 2), [head, ...lines.slice(0, at), ...drawn, ...lines.slice(at)].join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    const table = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const from = table.findIndex((l) => /\} table \d/u.test(l));
    const block = table.slice(from, table.findIndex((l, i) => i > from && !l.startsWith("  ")));
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: The south field\n${block.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("a copy of {");
    expect(s.text.split("\n").some((l) => l.includes(basename(slidePath(file, 3))) && EMPTY.test(l)), s.text).toBe(true);
  });
});
