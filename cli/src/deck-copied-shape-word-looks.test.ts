// A new line that copies a shape and changes some of its words: every word it keeps has the look it has in the copied
// shape, its face, size and colour, and a changed one the look of the word it stands for, as when a word is changed on
// its line in place. Words that are all new take the look most of the copied words' letters have, and a link stays behind.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const RED = { rgb: "B03A2E" } as const;
const GREY = { rgb: "5F6A6A" } as const;

const card = (name: string, y: number, runs: readonly GRun[]): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(1, y, 6, 0.9),
  fill: { rgb: "F2E6D9" },
  body: { paras: [{ runs }] },
});

/** Each run of the saved file's shape that holds `word`: its words, size, colour, face and marks. */
function runsOf(file: string, word: string): string[] {
  const sp = deckPart(file, "ppt/slides/slide1.xml")
    .split("<p:sp>")
    .find((s) => s.replace(/<[^>]+>/gu, "").includes(word));
  return (sp?.match(/<a:r>.*?<\/a:r>/gsu) ?? []).map((r) =>
    [
      /<a:t>(.*?)<\/a:t>/su.exec(r)?.[1] ?? "",
      / sz="(\d+)"/u.exec(r)?.[1],
      /srgbClr val="(\w+)"/u.exec(r)?.[1],
      /<a:latin typeface="([^"]+)"/u.exec(r)?.[1],
      / b="1"/u.test(r) ? "bold" : undefined,
      / i="1"/u.test(r) ? "italic" : undefined,
      r.includes("hlinkClick") ? "link" : undefined,
    ]
      .filter((x) => x !== undefined)
      .join(" "),
  );
}

/** The deck of one card of `runs`, its line copied to y 4 with its words turned by `to`, saved. */
async function copiedCard(runs: readonly GRun[], to: (line: string) => string): Promise<string> {
  const deck = smallDeck("Kiln rota", [{ layout: "Title Only", pieces: [titleOf("Kiln rota"), card("Card 2", 2, runs)] }]);
  const file = written("Kiln rota.pptx", deck);
  await ao("open", file);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  const line = /^\{\w+\} rounded rectangle .*$/mu.exec(text)?.[0] ?? "";
  const copy = to(line.replace(/^\{\w+\} /u, "").replace(/ y [\d.]+/u, " y 4.00"));
  writeFileSync(path, text.replace(line, () => `${line}\n${copy}`));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

const LEAD: readonly GRun[] = [
  { text: "Bisque ", size: 28, color: RED },
  { text: "ware cools ", size: 14, color: GREY, font: "Georgia" },
  { text: "overnight", size: 14, color: GREY },
];

it.each([
  [
    "its last word",
    (l: string) => l.replace("overnight", "outside"),
    "outside",
    ["Bisque  2800 B03A2E", "ware cools  1400 5F6A6A Georgia", "outside 1400 5F6A6A"],
  ],
  [
    "its first word",
    (l: string) => l.replace("Bisque", "Raku"),
    "Raku",
    ["Raku  2800 B03A2E", "ware cools  1400 5F6A6A Georgia", "overnight 1400 5F6A6A"],
  ],
  [
    "a word it adds",
    (l: string) => l.replace("cools", "cools slowly"),
    "slowly",
    ["Bisque  2800 B03A2E", "ware cools slowly  1400 5F6A6A Georgia", "overnight 1400 5F6A6A"],
  ],
])("keeps every word's look on a copy that changes %s", async (_, to, word, runs) => {
  const file = await copiedCard(LEAD, to);
  expect(runsOf(file, word)).toEqual(runs);
  expect(runsOf(file, "Bisque ware cools overnight")).toEqual([
    "Bisque  2800 B03A2E",
    "ware cools  1400 5F6A6A Georgia",
    "overnight 1400 5F6A6A",
  ]);
});

it("gives words that are all new the look most of the copied words have, not a lead-in's", async () => {
  const file = await copiedCard(LEAD, (l) => l.replace(/: .*$/u, ": Trug"));
  expect(runsOf(file, "Trug")).toEqual(["Trug 1400 5F6A6A Georgia"]);
});

it("keeps a lead-in's bold on the copy's own lead-in", async () => {
  const runs = [
    { text: "Quern:", size: 20, bold: true, color: RED },
    { text: " two loads", size: 14, color: GREY },
  ];
  const file = await copiedCard(runs, (l) => l.replace("Quern:", "Sieve:").replace("two", "four"));
  expect(runsOf(file, "Sieve")).toEqual(["Sieve: 2000 B03A2E bold", " four loads 1400 5F6A6A"]);
});

it("leaves the copied words' link behind and keeps their look", async () => {
  const runs = [
    { text: "Loads of ", size: 14, color: GREY },
    { text: "the kiln", size: 20, color: RED, link: { url: "https://example.org/loads" } },
    { text: " today", size: 14, color: GREY },
  ];
  const file = await copiedCard(runs, (l) => l.replace(/\[([^\]]+)\]\([^)]*\)/u, "$1").replace("today", "tonight"));
  expect(runsOf(file, "tonight")).toEqual([
    "Loads of  1400 5F6A6A",
    "the kiln 2000 B03A2E",
    " tonight 1400 5F6A6A",
  ]);
});
