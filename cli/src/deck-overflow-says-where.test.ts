// An overflow's ⚑ says where its text size goes: added to the end of the piece's line, which, done as it says, fits the
// words, for a body and a table alike. A subtitle is offered no other slide for its paragraphs, and a body set under
// its placeholder's size whose words fit at that size is told to delete its size, not to move a paragraph.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ITEMS = [
  "Tea at the door",
  "Knots for the lines",
  "Patching torn sails",
  "Spool sizes",
  "Tails and their weight",
  "Flying in a light wind",
  "Soup in the shed",
  "Kites with two lines",
  "Lamps for flying late",
  "Packing the kites away",
];

/** A new deck whose slide 2 holds `content`, saved; the deck's path and the save's text. */
async function slideOf(name: string, content: readonly string[]): Promise<{ file: string; text: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [`# slide · layout "${layout}"`, "title: The day", "content:", ...content, ""].join("\n"),
  );
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return { file, text: s.text };
}

const flagsOf = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => /^ {2}⚑ (?:overflows|the table's foot runs)/u.test(l));

/** The ⚑'s size added where it says, to the end of the line it names, and saved; the slide's ⚑ lines after. */
async function followed(file: string, flag: string): Promise<string[]> {
  const m = /add `· (text \d+ pt)` to the end of the `(\{[a-z0-9]+\})[^`]*` line/u.exec(flag);
  expect(m).not.toBeNull();
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.map((l) => (l.startsWith(`${m?.[2]} `) ? `${l} · ${m?.[1]}` : l)).join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  return flagsOf(file, 2);
}

it("says a body's size goes at the end of its line, and so written, its words fit", async () => {
  const { file } = await slideOf("Kite day.pptx", ITEMS.map((x) => `  • ${x}`));
  const [flag] = flagsOf(file, 2);
  expect(flag).toMatch(
    /^ {2}⚑ overflows by [\d.]+ in \(needs [\d.]+ in\): add `· text \d+ pt` to the end of the `\{[a-z0-9]+\} content ·` line, or move its last \d+ paragraphs to another slide, to keep its words inside$/u,
  );
  expect(await followed(file, flag ?? "")).toEqual([]);
});

it("says a table's size goes at the end of its line, and so written, it fits", async () => {
  const rows = Array.from({ length: 12 }, (_, i) => `  | Member ${i + 1} | ${i + 2} | Flown twice and patched before the winter |`);
  const { file } = await slideOf("Kite table.pptx", ["  | Member | Kites | Notes |", ...rows]);
  const [flag] = flagsOf(file, 2);
  expect(flag).toMatch(
    /: add `· text \d+ pt` to the end of the `\{[a-z0-9]+\} content · table 13 × 3 ·` line, or move its last \d+ rows? to another slide, to keep it inside$/u,
  );
  expect(await followed(file, flag ?? "")).toEqual([]);
});

it("offers a subtitle's paragraphs no other slide", async () => {
  const file = written("Kite club.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const lines = [
    "The first meeting of the kite club this year",
    "In the old drill hall at the top of the hill",
    "Spools, string and soup for all who come",
    "Bring a kite and a pair of gloves",
  ];
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(
      /^(\{[a-z0-9]+\} subtitle · [^:]*): \n {2}⚑ empty placeholder: a viewer sees nothing here$/mu,
      `$1\n${lines.map((l) => `  ${l}`).join("\n")}`,
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const [flag] = flagsOf(file, 1);
  expect(flag).toMatch(/^ {2}⚑ overflows by .*: add `· text \d+ pt` to the end of the `\{[a-z0-9]+\} subtitle ·` line to keep its words inside$/u);
});

it("tells a body set under its placeholder's size whose words fit there to delete its size", async () => {
  const { file } = await slideOf("Kite notes.pptx", ["  Bring gloves", "  Bring string"]);
  const path = slidePath(file, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^(\{[a-z0-9]+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu, "$1 · text 16 pt"),
  );
  const s = await ao("save", file);
  const fault = s.text.split("\n").find((l) => l.includes("text 16 pt, under the ")) ?? "";
  expect(fault).toMatch(/: text 16 pt, under the \d+ pt of its placeholder's body, at which its words fit: delete `text 16 pt` from its line$/u);
});
