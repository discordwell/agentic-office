// What one save adds is what was asked for, and no way of the deck's: where it writes a look on most of its new pieces
// and another on one, no ⚑ holds that one to the others, at that save or at the next. A caption, a source or a label is
// not asked to take the bullets the lists beside it have, in a deck that came with them either. A piece a save added
// has nothing to go back to, so its ⚑ does not say that deleting it puts it back.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const titled = (title: string, ...lines: string[]): string =>
  ['# slide · layout "Title Only"', `title: ${title}`, ...lines].join("\n");
const listed = (title: string, ...points: string[]): string =>
  titled(title, "text box · x 0.90 y 2.00 w 7.00 h 1.50 · text 18 pt", ...points.map((p) => `  • ${p}`));
const compared = (text: string): string[] =>
  text.split("\n").flatMap((l) => /⚑ .*(?:where the deck's|its place \(|put it back).*/u.exec(l)?.[0] ?? []);
const onSlides = (file: string, ...slides: number[]): string[] =>
  slides.flatMap((n) => compared(readFileSync(slidePath(file, n), "utf8")));

it("asks no bullet of a caption that one save adds with lists on other slides", async () => {
  const { file, saved } = await newDeck(
    titled("The kiln shed", "text box · x 0.90 y 5.80 w 8.00 h 0.50 · text 18 pt: The north wall is thicker to hold the heat."),
    listed("What is stacked", "Bowls on the low shelf", "Jugs on the high one"),
    listed("What is left", "Two crates of tiles", "One crate of lids"),
  );
  expect(saved).toMatch(/^Saved/mu);
  expect([...compared(saved), ...onSlides(file, 2, 3, 4)]).toEqual([]);
});

it("asks no bullet of a caption added to a deck whose text boxes are lists", async () => {
  const point = (text: string) => ({ runs: [{ text, size: 18 }], bullet: { char: "•" } });
  const lists = ["Bowls", "Jugs", "Tiles", "Lids"].map((what) => ({
    layout: "Title Only" as const,
    pieces: [
      titleOf(`${what} in the shed`),
      { kind: "shape" as const, name: "TextBox 2", textBox: true, box: { x: 900_000, y: 1_900_000, w: 6_000_000, h: 1_200_000 }, body: { paras: [point(`${what} on the low shelf`), point(`${what} on the high one`)] } },
    ],
  }));
  const file = written("Shed.pptx", smallDeck("Shed", lists));
  await ao("open", file);
  pieceAdded(file, 1, "text box · x 0.90 y 5.80 w 8.00 h 0.50 · text 18 pt: Counted on the first of the month");
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/^Saved/mu);
  expect([...compared(saved.text), ...onSlides(file, 1)]).toEqual([]);
});

const table = (title: string, size: number): string =>
  ['# slide · layout "Title and Content"', `title: ${title}`, `content: table · text ${size} pt`, "  | Shelf | Pots |", "  | Low | 41 |"].join("\n");

it("holds no table of a save to the size of the others it adds, nor does the next save", async () => {
  const { file, saved } = await newDeck(table("Bowls", 16), table("Jugs", 16), table("Tiles", 16), table("Lids", 22));
  expect([...compared(saved), ...onSlides(file, 5)]).toEqual([]);
  edit(file, 5, /\} Lids$/u, (l) => `${l} and knobs`);
  const next = await ao("save", file);
  expect(next.text).toMatch(/^Saved/mu);
  expect([...compared(next.text), ...onSlides(file, 5)]).toEqual([]);
  expect((await ao("open", file)).exit).toBe(0);
  expect(onSlides(file, 5)).toEqual([]);
});

it("holds no words of a save to the size, side and place of the others it adds", async () => {
  const words = (title: string, facts: string): string =>
    ['# slide · layout "Title and Content"', `title: ${title}`, `content${facts}`, "  • Stack the low shelf first", "  • Leave a hand between the pots"].join("\n");
  const set = " · x 1.50 y 2.40 w 8.00 h 3.00 · text 20 pt · centered";
  const { file, saved } = await newDeck(words("Bowls", set), words("Jugs", set), words("Tiles", set), words("Lids", ":"));
  expect(saved).toMatch(/^Saved/mu);
  expect([...compared(saved), ...onSlides(file, 5)]).toEqual([]);
});

it("says of a table added at another size than the deck's what they are, and not to put it back", async () => {
  const { file } = await newDeck(table("Bowls", 16), table("Jugs", 16), table("Tiles", 16), titled("Lids"));
  pieceAdded(file, 5, "table · x 0.90 y 2.00 w 6.00 h 1.00 · text 22 pt\n  | Shelf | Lids |\n  | Low | 12 |");
  const saved = await ao("save", file);
  const flag = "⚑ 22 pt where the deck's other tables are 16 pt";
  expect(compared(saved.text)).toEqual([flag]);
  expect(onSlides(file, 5)).toEqual([flag]);
  edit(file, 5, /⚑ 22 pt where/u, () => "");
  expect((await ao("save", file)).text).not.toContain("put back");
  expect(readFileSync(slidePath(file, 5), "utf8")).toContain(" · text 22 pt");
});
