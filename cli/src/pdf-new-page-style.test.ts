// A page put into a PDF looks as the file's other pages do: its first heading as those that open them and as high, a
// later one as those under them, and its text with their line spacing, their room between paragraphs and their sides.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, justified, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { linesMade, printedWords, wordAt } from "./testing/printed-words.ts";

afterEach(removeCopies);

const BLUE = "#1f4f7a";
const inBlue = (ops: string): string => `q 0.1216 0.3098 0.4784 rg ${ops} Q`;
const TEXT = [
  "The yard opened early in April and closed late in September, and all",
  "the machines but two came back on the day they were due, which is",
  "the best we have done in the nine years.",
];

/** A part of the report: a large heading 100 points down, text a line each 16 points, 24 between paragraphs. */
const part = (title: string, under: string): string[] => [
  inBlue(words(72, 100, title, "F 22")),
  ...TEXT.map((l, k) => words(72, 134 + 16 * k, l, "F 11")),
  ...TEXT.slice(1).map((l, k) => words(72, 190 + 16 * k, l, "F 11")),
  inBlue(words(72, 236, under, "B 13")),
  ...TEXT.map((l, k) => words(72, 256 + 16 * k, l, "F 11")),
];
const report = (): string =>
  written(
    "Tandem yard.pdf",
    drawnPdf([
      [inBlue(words(72, 260, "A season at the yard", "B 30")), words(72, 300, "For the members", "F 14")],
      part("The season in short", "Who came"),
      part("Machines and repairs", "What was bought"),
      part("Money", "What is left"),
    ]),
  );

/** `file` with a blank page put after its first. */
async function withPage(file: string): Promise<string> {
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").split("\n");
  const first = lines.findIndex((l) => l.startsWith("{"));
  writeFileSync(order, lines.toSpliced(first + 1, 0, "new page").join("\n"));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

const LONG =
  "When the shed roof went in the March gales I was not sure that we would open at all, but thirty of you came with ladders that Saturday and we were dry again by the evening.";

describe("the words of a new page", () => {
  it("open with the heading that opens the other pages, as high, and go on with the smaller one", async () => {
    const file = await withPage(report());
    const save = await linesMade(file, (l) => [...l, "# A letter from the chair", "Dear members,", LONG, "## How to help", "Write to the yard."], "02");
    expect(save.exit).toBe(0);
    expect(await wordAt(file, "letter", 2)).toMatchObject({ y: 100, size: 22, font: "Helvetica", colour: BLUE });
    expect(await wordAt(file, "help", 2)).toMatchObject({ size: 13, font: "Helvetica-Bold", colour: BLUE });
    expect(await wordAt(file, "Dear", 2)).toMatchObject({ size: 11, font: "Helvetica", colour: "#000000" });
  });

  it("stand as far apart as theirs, from the same side to the same side", async () => {
    const file = await withPage(report());
    await linesMade(file, (l) => [...l, "# A letter from the chair", "Dear members,", LONG, "# How to help", "Write to the yard."], "02");
    const now = await printedWords(file, 2);
    const starts = now.filter((w) => w.x0 < 75);
    expect(starts.map((w) => [w.text, Math.round(w.x0), w.y])).toEqual([
      ["A", 72, 100],
      ["Dear", 72, 134],
      ["When", 72, 158],
      [expect.any(String), 72, 174],
      [expect.any(String), 72, 190],
      ["How", 72, 220],
      ["Write", 72, 240],
    ]);
    const right = Math.max(...(await printedWords(file, 3)).map((w) => w.x1));
    expect(Math.max(...now.map((w) => w.x1))).toBeLessThanOrEqual(right);
  });

  it("keep to what a line says of its own look and place", async () => {
    const file = await withPage(report());
    await linesMade(file, (l) => [...l, "{40% down, centred, 30 pt, black} # A letter", "{centred} From the chair", "In the spring"], "02");
    const [title, from, last] = [await wordAt(file, "letter", 2), await wordAt(file, "From", 2), await wordAt(file, "In", 2)];
    expect(title).toMatchObject({ size: 30, colour: "#000000" });
    expect(title.y).toBeGreaterThan(300);
    expect(from.x0).toBeGreaterThan(200);
    expect(last.x0).toBeGreaterThan(200);
  });

  it("run from side to side where the file's text does", async () => {
    const lines = ["The yard opened early in the", "month of April and closed late", "in September when it was wet", "and cold."];
    const file = await withPage(written("Tandem yard.pdf", drawnPdf([80, 90, 100].map((y) => justified(y, lines)))));
    const save = await linesMade(file, (l) => [...l, "When the shed roof went in the gales I was not sure that we would open at all, but thirty of you came with ladders"], "02");
    expect(save.exit).toBe(0);
    const rows = [...Map.groupBy(await printedWords(file, 2), (w) => w.y).values()].map((r) => r.at(-1)?.x1 ?? 0);
    expect(rows.length).toBeGreaterThan(2);
    for (const x of rows.slice(0, -1)) expect(Math.abs(x - 332)).toBeLessThan(1);
    expect(rows.at(-1)).toBeLessThan(330);
  });

  it("are refused past the foot of the file's text, with the way to a page of their own", async () => {
    const file = await withPage(report());
    const save = await linesMade(file, (l) => [...l, ...Array.from({ length: 30 }, (_, k) => `Machine ${k + 1} came back.`)], "02");
    expect(save.exit).toBe(1);
    expect(save.text).toMatch(/pages\/02\.md line 29: the page is full: .* 89% down\. Write it on a page of its own \(`new page` in page-order\.md\)/u);
    expect(save.text.match(/the page is full/gu)).toHaveLength(4);
  });
});

describe("a heading put lower down a page", () => {
  it("is the smaller one, not the one that opens the page", async () => {
    const file = report();
    const save = await linesMade(file, (l) => [...l, "# What comes next"], "03");
    expect(save.exit).toBe(0);
    expect(await wordAt(file, "next", 3)).toMatchObject({ size: 13, font: "Helvetica-Bold", colour: BLUE });
  });
});
