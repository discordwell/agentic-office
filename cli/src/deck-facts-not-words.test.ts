// A piece's facts typed where its words go, after its line's colon or alone on a line under it, set the piece as they
// do on its line: they are never words on the slide. A paragraph that only starts like a fact is words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

/** A new deck with a second slide of these lines on the layout of `places`, saved, and what the save said. */
async function deckWith(
  places: string,
  ...lines: string[]
): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
  const file = written("Peat cutting.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = [`# slide · layout "${layoutWith(file, places)}"`, ...lines];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${slide.join("\n")}\n`);
  return { file, ...(await ao("save", file)) };
}

/** Each line of slide 2 read anew, without its anchor, its box and its ⚑ lines. */
async function linesOf(file: string): Promise<string[]> {
  return (await reread(file, 2))
    .split("\n")
    .filter((l) => l !== "" && !l.trim().startsWith("⚑"))
    .map((l) => l.replace(/\{[a-z0-9]+\} /u, ""));
}
const sizeOf = (lines: readonly string[], name: string): string =>
  / · (text [\d.–]+ pt)/u.exec(lines.find((l) => l.startsWith(`${name} ·`)) ?? "")?.[1] ?? "none";

const LAYOUT = "title, content";

it("reads a size after a new placeholder's colon as its size, with words after it or bullets under it", async () => {
  const { file, text, exit } = await deckWith(
    LAYOUT,
    "title: text 30 pt: Spades and slanes",
    "content: · text 18 pt",
    "  • Skim the turf",
    "  • Stack the sods",
  );
  const lines = await linesOf(file);
  expect({ exit, title: sizeOf(lines, "title"), content: sizeOf(lines, "content") }).toEqual({
    exit: 0,
    title: "text 30 pt",
    content: "text 18 pt",
  });
  expect(lines).toEqual(expect.arrayContaining(["  Spades and slanes", "  • Skim the turf", "  • Stack the sods"]));
  expect(lines.filter((l) => /^ .*text \d/u.test(l))).toEqual([]);
  expect(text).toContain(
    "Read otherwise than typed:\n- slides/01a.md line 2: `text 30 pt` is read as the text size of title, not as words on the slide",
  );
});

it("reads a placeholder's line that gives its size before the colon as that placeholder's", async () => {
  const { file, exit } = await deckWith(
    LAYOUT,
    "title: Spades and slanes",
    "content · text 18 pt:",
    "  • Skim the turf",
  );
  const lines = await linesOf(file);
  expect({ exit, content: sizeOf(lines, "content") }).toEqual({ exit: 0, content: "text 18 pt" });
  expect(lines).toEqual(expect.arrayContaining(["  Spades and slanes", "  • Skim the turf"]));
});

it("sizes a new slide's table by the size typed after the word table", async () => {
  const { file, exit } = await deckWith(
    LAYOUT,
    "title: Stacks by ditch",
    "content: table · text 12 pt",
    "  | Ditch | Stacks |",
    "  | Long ditch | 40 |",
  );
  expect({ exit, content: sizeOf(await linesOf(file), "content") }).toEqual({ exit: 0, content: "text 12 pt" });
});

it("reads a size alone on a line above a standing body's paragraphs as the body's, once", async () => {
  const { file } = await deckWith(LAYOUT, "title: Spades and slanes", "content:", "  • Skim the turf", "  • Stack the sods");
  edit(file, 2, /\} content · /u, (l) => `${l}\n  text 20 pt`);
  const saved = await ao("save", file);
  const lines = await linesOf(file);
  expect({ exit: saved.exit, size: sizeOf(lines, "content") }).toEqual({ exit: 0, size: "text 20 pt" });
  expect(lines.filter((l) => l.startsWith("  "))).toEqual(["  Spades and slanes", "  • Skim the turf", "  • Stack the sods"]);
  expect(saved.text).toMatch(/line 5: `text 20 pt` is read as the text size of \{[a-z0-9]+\} content, not as words/u);
});

it("keeps a standing text box's words where a size alone is typed over them", async () => {
  const { file } = await deckWith(
    "title",
    "title: Spades and slanes",
    "text box · x 0.90 y 2.00 w 8.00 h 0.80: Skim the turf first",
  );
  edit(file, 2, /\} text box · /u, (l) => l.replace(/: Skim the turf first$/u, ": · text 28 pt"));
  const saved = await ao("save", file);
  const box = (await linesOf(file)).find((l) => l.startsWith("text box ·")) ?? "";
  expect({ exit: saved.exit, box }).toEqual({
    exit: 0,
    box: expect.stringMatching(/ · text 28 pt\b.*: Skim the turf first$/u),
  });
});

it("writes a paragraph that only starts like a fact as words", async () => {
  const { file, text } = await deckWith(
    LAYOUT,
    "title: text 30 pt is loud",
    "content:",
    "  • text 18 pt is too small for a hall",
    "  • fits, or so the smith says",
  );
  expect(await linesOf(file)).toEqual(
    expect.arrayContaining([
      "  text 30 pt is loud",
      "  • text 18 pt is too small for a hall",
      "  • fits, or so the smith says",
    ]),
  );
  expect(text).not.toContain("Read otherwise");
});
