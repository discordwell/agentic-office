// Bold and italic typed beside the words of a slide's line as a look is typed elsewhere, `[bold] Net the beds` or `Net
// the beds · bold`, are the marks of those words. A size typed so after words that stand is words, and the receipt says
// where a look goes, for a slide may name type sizes.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose second slide holds a list and a table, open, and what its save says. */
async function allotment(): Promise<string> {
  const file = written("Allotment.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = ["# slide · layout \"Title and Content\"", "title: Jobs for May", "content:", "- Net the beds", "- Stake the peas", "table · x 1 y 5 w 6 h 1", "  | Bed | Crop |", "  | North | Peas |"];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  return file;
}

it.each([
  ["before a line's words", /Net the beds/u, "• Net the beds", "• [bold] Net the beds", "• **Net the beds**"],
  ["before its bullet", /Net the beds/u, "• Net the beds", "[bold] • Net the beds", "• **Net the beds**"],
  ["after them in a [ ]", /Net the beds/u, "Net the beds", "Net the beds [italic]", "• *Net the beds*"],
  ["after them as a piece's look", /Net the beds/u, "Net the beds", "Net the beds · bold", "• **Net the beds**"],
  ["on a line typed anew", /Net the beds/u, /.*Net the beds.*/u, "  - Water the leeks [bold]", "• **Water the leeks**"],
  ["with an underline", /Net the beds/u, "Net the beds", "[underlined] Net the beds", "<u>Net the beds</u>"],
  ["in a cell", /Peas/u, "Peas", "Peas · bold", "**Peas**"],
])("a look %s is its marks", async (_, line, words, typed, shows) => {
  const file = await allotment();
  edit(file, 2, line, (l) => l.replace(words, typed));
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toMatch(/is read as the marks of its words/u);
  const now = await reread(file, 2);
  expect(now).toContain(shows);
  expect(now).not.toMatch(/\[(?:bold|italic|underlined)\]|· bold/u);
});

it("a size typed after them in a [ ] is refused with where it goes", async () => {
  const file = await allotment();
  edit(file, 2, /Net the beds/u, (l) => `${l} [text 24 pt]`);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain("write `text 24 pt` on the line of its piece");
});

it.each(["Net the beds [north]", "Net the beds [red]", "Net the beds · north"])("%s is words", async (typed) => {
  const file = await allotment();
  edit(file, 2, /Net the beds/u, (l) => l.replace("Net the beds", typed));
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).not.toMatch(/marks of its words|stands there as words/u);
  expect(await reread(file, 2)).toContain(`• ${typed}`);
});

it("a size after words that stand is words, and said", async () => {
  const file = await allotment();
  edit(file, 2, /Net the beds/u, (l) => `${l} · 24 pt`);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toContain("`· 24 pt` stands there as words. For a look, take it out and write `text 24 pt` on the line of its piece");
  expect(await reread(file, 2)).toContain("Net the beds · 24 pt");
});
