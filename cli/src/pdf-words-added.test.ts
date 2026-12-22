// A new line in a page's file, pages/NN.md, is printed on that page: under the line it follows and like it, or at the
// place and in the look its braces say; in the page's own font, or where that lacks its letters in one of the machine
// or beside the file, of which the file gains only the letters set. A line with no room, or that no font holds, is
// named with what to write.
import { copyFileSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { partOf } from "./testing/embedded-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { advanceOf, madeFont } from "./testing/made-font.ts";
import { inkOf, linesMade, printedText, printedWords, wordAt } from "./testing/printed-words.ts";

afterEach(removeCopies);

const CARD = [
  words(72, 60, "Tandem hire", "B 20"),
  words(72, 100, "Half day: 18 pounds", "F 12"),
  words(72, 128, "Full day: 31 pounds", "F 12"),
];
const card = (): string => written("Tandem card.pdf", drawnPdf([CARD]));

const SIGNS = "目录第一章市集";
/** A font beside the file, in either kind of outlines, with 9000 glyphs no letter names. */
function beside(file: string, outlines: "truetype" | "cff", letters = SIGNS): number {
  const path = join(dirname(file), "Stall Gothic.otf");
  writeFileSync(path, madeFont({ family: "Stall Gothic", letters, outlines, spare: 9000 }));
  return statSync(path).size;
}

describe("a new line of a page's file", () => {
  it("is printed under the line it follows, like it, and the page's other words stay", async () => {
    const file = card();
    const before = await printedWords(file);
    const save = await linesMade(file, (l) => [...l, "Tickets at the gate"]);
    const now = await printedWords(file);
    expect({ exit: save.exit, old: now.slice(0, before.length), text: await printedText(file) }).toEqual({
      exit: 0,
      old: before,
      text: "Tandem hire Half day: 18 pounds Full day: 31 pounds Tickets at the gate",
    });
    const like = await wordAt(file, "Full");
    // The page's two entries stand 28 points apart, and so does the third.
    expect(await wordAt(file, "Tickets")).toMatchObject({ x0: 72, y: like.y + 28, font: like.font, size: like.size });
    expect(save.text).toMatch(/pages\/01\.md line \d+: "Tickets at the gate" is printed/u);
  });

  it("stands where its braces say, in the size, weight and colour they say", async () => {
    const file = card();
    const save = await linesMade(file, (l) => [...l, "{50% down, 25% across, 20 pt, bold, red} Closed on Monday"]);
    expect(save.exit).toBe(0);
    const word = await wordAt(file, "Closed");
    expect([Math.round(word.x0), word.size, /bold/iu.test(word.font)]).toEqual([153, 20, true]);
    // The letters' top is half way down a page 792 points high.
    expect(word.y).toBeGreaterThan(396 + 12);
    expect(word.y).toBeLessThan(396 + 20);
  });

  it("breaks where it is wider than the page's text, and stands in the middle where it says so", async () => {
    const file = card();
    const long = "The yard is shut on the second Monday of each month from November to March and on every public holiday of the year";
    await linesMade(file, (l) => [...l, long, "{centred} Gantry Yard"]);
    const all = await printedWords(file);
    const [first, last, mid] = ["The", "year", "Gantry"].map((t) => all.find((w) => w.text === t));
    expect(last?.y).toBeGreaterThan(first?.y ?? 0);
    expect(Math.max(...all.map((w) => w.x1))).toBeLessThan(612 - 72 + 1);
    const yard = await wordAt(file, "Yard");
    expect(Math.abs(((mid?.x0 ?? 0) + yard.x1) / 2 - 306)).toBeLessThan(1);
  });

  it("goes on a page beside a changed line, each to its own", async () => {
    const file = card();
    const save = await linesMade(file, (l) => l.flatMap((x) => (x.includes("31 pounds") ? [x.replace("31 pounds", "33 pounds"), "Children ride free"] : [x])));
    expect({ exit: save.exit, text: await printedText(file) }).toEqual({
      exit: 0,
      text: "Tandem hire Half day: 18 pounds Full day: 33 pounds Children ride free",
    });
  });

  it("is taken back by undo, and another goes under it after a save", async () => {
    const file = card();
    const before = readFileSync(file);
    await linesMade(file, (l) => [...l, "Children ride free"]);
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(readFileSync(file).equals(before)).toBe(true);
    await linesMade(file, (l) => [...l, "Children ride free"]);
    await linesMade(file, (l) => [...l, "Dogs on a lead"]);
    expect(await printedText(file)).toMatch(/Children ride free Dogs on a lead$/u);
  });
});

describe("letters the page's fonts lack", () => {
  it.each(["truetype", "cff"] as const)("are drawn from a part of a font that holds them alone (%s)", async (outlines) => {
    const file = card();
    const size = beside(file, outlines);
    const was = statSync(file).size;
    const save = await linesMade(file, (l) => [...l, `{60% down, "Stall Gothic"} ${SIGNS}`]);
    expect({ exit: save.exit, text: await printedText(file) }).toMatchObject({ exit: 0 });
    expect(await printedText(file)).toContain(SIGNS);
    // Seven letters of a font of thousands of glyphs: the file gains a hundredth of it.
    expect(size).toBeGreaterThan(200_000);
    expect(statSync(file).size - was).toBeLessThan(4000);
    const part = await partOf(file, "StallGothic");
    expect({ ...part, program: 0 }).toEqual({
      encoding: "Identity-H",
      glyphs: outlines === "truetype" ? "Identity" : null,
      codes: 7,
      widths: [...SIGNS].map(advanceOf),
      text: SIGNS,
      program: 0,
    });
    // Each letter is a solid box: the page is dark where they stand.
    const word = await wordAt(file, SIGNS);
    for (const k of [0, 1, 2, 3, 4, 5, 6]) {
      const x = word.x0 + 12 * k;
      expect(await inkOf(file, { x0: x + 1.2, top: word.y - 3, x1: x + 2.8, bottom: word.y - 0.6 })).toBeGreaterThan(0.6);
    }
  });

  it("are named where no font holds them, with how to name one that does", async () => {
    const file = card();
    const save = await linesMade(file, (l) => [...l, "Gate \ufdd0 opens"]);
    expect({ exit: save.exit, text: await printedText(file) }).toEqual({
      exit: 1,
      text: "Tandem hire Half day: 18 pounds Full day: 31 pounds",
    });
    expect(save.text).toMatch(/pages\/01\.md line \d+: no font of the file or of this machine holds "\ufdd0": name one that does/u);
  });

  it("are named where they join with those beside them, which ao does not set", async () => {
    const file = card();
    const save = await linesMade(file, (l) => [...l, "السوق"]);
    expect(save.exit).toBe(1);
    expect(save.text).toMatch(/line \d+: "ا", .* are letters that join or turn with those beside them, which ao does not set on a page/u);
  });
});

describe("a new line with no room", () => {
  it("is not printed over other words, and the place the save names takes it", async () => {
    const file = card();
    const save = await linesMade(file, (l) => [...l, "{12% down} Children ride free"]);
    expect({ exit: save.exit, text: await printedText(file) }).toMatchObject({ exit: 1 });
    const said = /line \d+: it would stand on "Half day: 18 pounds" there \(12% down\), and the page is free for it at \d+% down: write `([^`]+)`/u.exec(save.text);
    expect(said).not.toBeNull();
    expect((await linesMade(file, (l) => [...l, said?.[1] ?? ""])).exit).toBe(0);
    expect(await printedText(file)).toContain("Children ride free");
  });

  it("is not printed over a rule, off the paper or in braces ao does not read", async () => {
    const file = written("Ruled.pdf", drawnPdf([[...CARD, rule(72, 300, 500, 300)]]));
    const save = await linesMade(file, (l) => [...l, "{37.5% down} Over the rule", "{99% down} Off the page", "{three down} Nowhere"]);
    expect(save.exit).toBe(1);
    expect(save.text).toContain("it would stand on a line or a picture there");
    expect(save.text).toContain("it would run off the paper there");
    expect(save.text).toMatch(/"three down" in its braces is nothing ao reads: write a new line as `\{N% down/u);
  });
});

it("is printed in the same look on a copy whose content leaves its space turned over", async () => {
  // As a browser prints: the page's space is set upside down at the start and never put back.
  const file = written("Flipped.pdf", drawnPdf([["1 0 0 -1 0 792 cm BT /F 12 Tf 1 0 0 -1 72 100 Tm (Pay at the gate) Tj ET"]]));
  copyFileSync(file, `${file}.was`);
  expect((await linesMade(file, (l) => [...l, "Or by post"])).exit).toBe(0);
  expect(await wordAt(file, "Or")).toMatchObject({ x0: 72, size: 12 });
});
