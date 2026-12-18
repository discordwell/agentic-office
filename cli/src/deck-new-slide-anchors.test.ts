// A new slide written in the folder's own form, its lines carrying anchors the deck does not have: each line is read
// as the new piece its words name, the receipt says once that the anchors are left out, and the slide holds its title,
// its table with its alt text, and its notes. A new slide's table written with no anchors keeps its alt text too.
import { readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function newDeck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  return file;
}

const slideFiles = (file: string): string[] => readdirSync(join(`${file}.ao`, "slides")).sort();

it("reads a new slide's anchored lines as new pieces and keeps its title, table, alt and notes", async () => {
  const file = await newDeck("Damson crates.pptx");
  writeFileSync(
    join(`${file}.ao`, "slides/01a-damsons.md"),
    [
      '# slide 1a · layout "Title and Content"',
      "{qq7001} title · x 0.92 y 0.40 w 11.50 h 1.45 · fits: Damson crates by farm",
      "{qq7002} content · table 3 × 2 · x 0.92 y 1.90 w 11.50 h 3.00",
      "  alt: Crates of damsons from each farm",
      "  | Farm | Crates |",
      "  | Wyecombe | 31 |",
      "  | Holloway End | 46 |",
      "notes {qq7003}:",
      "Holloway End sent the most.",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const slide = await reread(file, 2);
  const lines = slide.split("\n").map((l) => l.trim());
  expect({
    exit: saved.exit,
    said: /\{qq7001\} and \{qq7002\} are no anchors of this deck/u.test(saved.text),
    notWritten: /Not written/u.test(saved.text),
    title: lines.some((l) => /^\{[a-z0-9]+\} Damson crates by farm$/u.test(l)),
    table: / table 3 × 2 /u.test(slide),
    rows: [/\} Farm \|/u, /\} Wyecombe \|/u, /\} Holloway End \|/u].map((re) =>
      re.test(slide),
    ),
    alt: lines.includes("alt: Crates of damsons from each farm"),
    notes: lines.some((l) => /^\{[a-z0-9]+\} Holloway End sent the most\.$/u.test(l)),
    empty: /empty placeholder/u.test(slide),
    files: slideFiles(file).length,
  }).toEqual({
    exit: 0,
    said: true,
    notWritten: false,
    title: true,
    table: true,
    rows: [true, true, true],
    alt: true,
    notes: true,
    empty: false,
    files: 2,
  });
});

it("writes the alt text of a new slide's table written with no anchors", async () => {
  const file = await newDeck("Pear boxes.pptx");
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      '# slide · layout "Title and Content"',
      "title: Pear boxes by week",
      "content:",
      "  | Week | Boxes |",
      "  | First | 12 |",
      "  | Second | 19 |",
      "  alt: Boxes of pears packed each week",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const lines = (await reread(file, 2)).split("\n").map((l) => l.trim());
  expect({
    exit: saved.exit,
    notWritten: /Not written/u.test(saved.text),
    alt: lines.includes("alt: Boxes of pears packed each week"),
  }).toEqual({ exit: 0, notWritten: false, alt: true });
});
