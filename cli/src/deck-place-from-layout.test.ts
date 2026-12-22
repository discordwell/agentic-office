// A content placeholder's place is the box its layout declares, unless the deck's slides of the layout put it elsewhere
// by habit: a table there is as tall as its rows, so slides that hold tables make no place of their height for a slide
// of bullets. A box a save moves off its place keeps its ⚑, which names whether the place is the layout's or the deck's.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BULLETS = [
  "Pellam output rose from 310 to 344 crates over the season",
  "Corrig returns fell to 2.8% after the new sorting line",
  "Hasket deliveries reached 94% on time in the second half",
  "Tarrow yard spend was 9 over plan for the half year",
  "Selkie crews logged 1,118 shifts across both depots",
  "Ewart kilns ran 14 days longer than planned in the cold spell",
  "Moor lots cut empty runs by a fifth after the new rota",
];

const bullets = (title: string, lines: readonly string[]): string =>
  [
    '# slide · layout "Title and Content"',
    `title: ${title}`,
    "content:",
    ...lines.map((l) => `  • ${l}`),
    "",
  ].join("\n");

const table = (title: string): string =>
  [
    '# slide · layout "Title and Content"',
    `title: ${title}`,
    "content:",
    "  | Week | Crates | Returns |",
    ...[1, 2, 3, 4, 5, 6].map((n) => `  | W${n} | ${130 + n} | 3.${n}% |`),
    "",
  ].join("\n");

/** A new deck with the slides `files` holds after its cover, saved: the deck's path. */
async function deckOf(name: string, files: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  files.forEach((text, i) =>
    writeFileSync(join(`${file}.ao`, "slides", `${String(i + 2).padStart(2, "0")}.md`), text),
  );
  const save = await ao("save", file);
  if (save.exit !== 0) throw new Error(save.text);
  return file;
}

const CONTENT = /^\{\w+\} content · x /u;
const HABIT = "  ⚑ 0.55 in above its place (y 2.20, a habit of the deck)";
const placeFlags = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => /its place \(/u.test(l));

describe("a slide of bullets at its layout's place, beside slides of tables on that layout", () => {
  it("is not flagged as off its place", async () => {
    const file = await deckOf("Kiln ledger.pptx", [
      bullets("Kiln ledger", BULLETS),
      table("Kiln figures"),
      table("Kiln figures"),
    ]);
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect(text).toMatch(/· x 0\.60 y 1\.65 w 12\.13 h 4\.90 · /u);
    expect(placeFlags(file, 2)).toEqual([]);
  });

  it("is flagged against its layout's place once a save moves it down", async () => {
    const file = await deckOf("Kiln ledger two.pptx", [
      bullets("Kiln ledger", BULLETS.slice(0, 3)),
      table("Kiln figures"),
      table("Kiln figures"),
    ]);
    edit(file, 2, CONTENT, (l) => l.replace("y 1.65 w 12.13 h 4.90", "y 2.65 w 12.13 h 3.90"));
    await ao("save", file);
    expect(placeFlags(file, 2)).toEqual([
      "  ⚑ 1.00 in below its place (y 1.65, declared by the layout) (delete this line to put it back)",
    ]);
  });
});

it("names a place the deck's slides keep by habit as the deck's", async () => {
  const short = BULLETS.slice(0, 2);
  const file = await deckOf("Kiln ledger three.pptx", [
    bullets("Pellam", short),
    bullets("Corrig", short),
    bullets("Hasket", short),
    bullets("Tarrow", short),
  ]);
  for (const n of [2, 3, 4])
    edit(file, n, CONTENT, (l) => l.replace("y 1.65 w 12.13 h 4.90", "y 2.20 w 12.13 h 3.00"));
  await ao("save", file);
  expect(placeFlags(file, 5)).toEqual([HABIT]);
});

it("offers no put back to a habit's place too short for the words a save gave a box", async () => {
  const short = BULLETS.slice(0, 2);
  const file = await deckOf("Kiln ledger four.pptx", [
    bullets("Pellam", short),
    bullets("Corrig", short),
    bullets("Hasket", short),
    bullets("Tarrow", short),
  ]);
  for (const n of [2, 3, 4])
    edit(file, n, CONTENT, (l) => l.replace("y 1.65 w 12.13 h 4.90", "y 2.20 w 12.13 h 2.00"));
  // The same save gives slide 5's box five bullets more, which a box 2.00 in high cannot hold.
  const path = slidePath(file, 5);
  const more = BULLETS.slice(2).map((l) => `\n  • ${l}`).join("");
  const lines = /(\n {2}\{\w+\} • [^\n]*)+/u;
  writeFileSync(path, readFileSync(path, "utf8").replace(lines, (m) => m + more));
  await ao("save", file);
  expect(placeFlags(file, 5)).toEqual([HABIT]);
});
