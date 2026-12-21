// A copied slide's file with lines of its own: `- ` items and rows typed at the left edge right under their pieces
// block or table are its items and rows, on a copy and on a slide the deck has; where a line that replaces a piece is
// refused, for one of its items too, the piece stays and the receipt says once what the copy holds; and a copy of a
// slide an earlier save added keeps the lines written on it.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOX = "text box · x 1.00 y 2.00 w 6.00 h 2.00";
const LATER = "text box · x 1.00 y 6.00 w 6.00 h 0.50: glaze by dusk";
const PIECES = ["pieces · row", "- heading: Bisque", "  text: slow", "- heading: Raku", "  text: quick"];
const ROWS = ["table · x 1.00 y 2.00 w 6.00 h 1.20", "| stage | hours |", "| Bisque | 9 |", "| Raku | 2 |"];
const BAD = ["pieces · row", "  - colour: Bisque", "  - heading: Raku"];

/** A deck whose second slide holds a title and one text box, "forty pots". */
async function deck(): Promise<string> {
  const file = written("Sagger.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    `# slide · layout "${layout}"\ntitle: Sagger tally\n${BOX}: forty pots\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  // Opened afresh, so its lines show the slide as any deck's.
  expect((await ao("close", file)).exit).toBe(0);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file written as `name`, its text box's line and those under it replaced by `lines`. */
function boxReplaced(file: string, name: string, lines: readonly string[]): void {
  const text = readFileSync(slidePath(file, 2), "utf8");
  const now = text.replace(/^\{[a-z0-9]+\} text box .*\n(?: {2}.*\n)*/mu, `${lines.join("\n")}\n`);
  expect(now).not.toBe(text);
  writeFileSync(join(`${file}.ao`, "slides", name), now);
}

const slides = (file: string): number => readdirSync(join(`${file}.ao`, "slides")).length;

it.each([
  ["items", "pieces block", PIECES, /^\{[a-z0-9]+\} group "Pieces" /mu, "the `- ` items typed at the left edge under this pieces block are read as its items"],
  ["rows", "table", ROWS, /^\{[a-z0-9]+\} table 3 × 2 /mu, "the rows typed at the left edge under this table are read as its rows"],
])("takes %s typed at the left edge under a new %s, on a copied slide and on the slide itself", async (_, __, lines, made, note) => {
  for (const copy of [true, false]) {
    const file = await deck();
    boxReplaced(file, copy ? "02a.md" : basename(slidePath(file, 2)), [...lines, LATER]);
    const saved = await ao("save", file);
    expect(saved.text).toContain(note);
    expect(saved.text).not.toMatch(/ot written/u);
    const now = await reread(file, copy ? 3 : 2);
    expect(now).toMatch(made);
    expect(now).toContain(": glaze by dusk\n");
    expect(now).not.toContain("forty pots");
    expect(slides(file)).toBe(copy ? 3 : 2);
  }
});

it("keeps the piece a refused pieces block was to replace on a copy, and says in one place what the copy holds", async () => {
  const file = await deck();
  boxReplaced(file, "02a.md", [...BAD, LATER]);
  const saved = await ao("save", file);
  expect(saved.text).toMatch(
    /^slides\/03-[a-z0-9]+\.md, the copy, holds its slide's pieces as copied above and the change listed next\. It still holds \{[a-z0-9]+\} text box, which a line not written was to replace\.$/mu,
  );
  expect(saved.text).not.toContain("None of them was written");
  const now = await reread(file, 3);
  expect(now).toContain(": forty pots\n");
  expect(now).toContain(": glaze by dusk\n");
  expect(saved.exit).toBe(1);
});

it("says once what a slide written ahead of its own file holds, with no word that nothing of it was written", async () => {
  const file = await deck();
  boxReplaced(file, "01b.md", [...BAD, LATER]);
  const saved = await ao("save", file);
  expect(saved.text.match(/`colour:` is not a piece's key/gu)).toHaveLength(1);
  expect(saved.text).not.toContain("None of them was written");
  const text = [2, 3].map((n) => readFileSync(slidePath(file, n), "utf8"));
  expect(text.filter((t) => t.includes(": forty pots\n"))).toHaveLength(2);
  expect(text.filter((t) => t.includes("  - colour: Bisque\n"))).toHaveLength(1);
});

it("keeps a piece whose place a pieces block with a wrong item was to take, on a slide that stays", async () => {
  const file = await deck();
  boxReplaced(file, basename(slidePath(file, 2)), BAD);
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/\{[a-z0-9]+\} text box, deleted, is not deleted either, since the pieces written in its place/u);
  expect(await reread(file, 2)).toContain(": forty pots\n");
});

it("writes a line added on a copy of a slide the save before added", async () => {
  const file = await deck();
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides", "02a.md"),
    `# slide · layout "${layout}"\ntitle: Quern tally\ncontent:\n  ash glaze\n  tin glaze\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  const text = readFileSync(slidePath(file, 3), "utf8");
  writeFileSync(join(`${file}.ao`, "slides", "03a.md"), text.replace(/^( {2}.*tin glaze)$/mu, "$1\n  salt glaze"));
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  expect(await reread(file, 4)).toMatch(/Quern tally\n(?:.*\n)*.*tin glaze\n {2}\{[a-z0-9]+\} (?:• )?salt glaze\n/u);
});
