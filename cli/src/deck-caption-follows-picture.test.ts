// A picture made narrower takes the caption lined up with it along: the caption takes the picture's width while its
// words fit there. Words that do not keep the caption's width, or where that would run over another piece or past the
// slide, the caption takes the picture's width and grows to its words. No save makes a caption overflow.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const LONG = "Two pots of medlar jam cooling on the north sill";

/** Slide 2 with a picture 4.00 in square at x 1.00 y 1.60, its caption under it as wide, and `more` lines. */
async function deck(name: string, words: string, more: readonly string[] = []): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "jam.png"), framedSquarePng(80, 20, 60));
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [
      `# slide · layout "${only}"`,
      "title: Medlars keep best in the cold",
      "picture · x 1.00 y 1.60 w 4.00 h 4.00: jam.png",
      "  alt: Medlar jam",
      `text box · x 1.00 y 5.70 w 4.00 h 0.40 · text 12 pt: ${words}`,
      ...more,
      "",
    ].join("\n"),
  );
  await ao("save", file);
  expect(await reread(file, 2)).toContain("x 1.00 y 5.70 w 4.00 h 0.40");
  return file;
}

/** The picture given `box` on its line and saved; the receipt, and the caption's line and flags read anew. */
async function moved(file: string, box: string, words: string): Promise<{ text: string; line: string; flags: string }> {
  edit(file, 2, /^\{[a-z0-9]+\} picture /u, (l) => l.replace(/x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/u, box));
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  const lines = (await reread(file, 2)).split("\n");
  const k = lines.findIndex((l) => l.includes(words));
  const under = lines.slice(k + 1);
  const end = under.findIndex((l) => !l.startsWith("  "));
  return { text: s.text, line: lines[k] ?? "", flags: under.slice(0, end < 0 ? 0 : end).join("\n") };
}

it("takes the picture's width while its words fit there", async () => {
  const file = await deck("Medlar jam short.pptx", "Medlar jam, day two");
  const now = await moved(file, "x 6.00 y 2.00 w 3.00 h 3.00", "Medlar jam, day two");
  expect(now.line).toContain("x 6.00 y 5.10 w 3.00 h 0.40");
});

it("keeps its width where its words need it, in the middle of a picture in the slide's middle", async () => {
  const file = await deck("Medlar jam middle.pptx", LONG);
  const now = await moved(file, "x center y 2.00 w 2.00 h 2.00", LONG);
  expect(now.line).toContain("x 4.67 y 4.10 w 4.00 h 0.40");
  expect(now.text).not.toContain("overflows");
  expect(now.flags).not.toContain("overflows");
});

it("takes the picture's width and grows to its words where its own would run over a piece or past the slide", async () => {
  const beside = await deck("Medlar jam beside.pptx", LONG, [
    "text box · x 5.60 y 1.60 w 6.00 h 4.00 · text 18 pt: Betony dries in a week",
  ]);
  const near = await moved(beside, "x 3.40 y 2.20 w 2.00 h 2.00", LONG);
  expect(near.line).toMatch(/x 3\.40 y 4\.30 w 2\.00 h 0\.[5-9]\d/u);
  expect(near.flags).not.toContain("overflows");

  const edge = await deck("Medlar jam edge.pptx", LONG);
  const right = await moved(edge, "x 10.80 y 2.20 w 2.00 h 2.00", LONG);
  expect(right.line).toMatch(/x 10\.80 y 4\.30 w 2\.00 h 0\.[5-9]\d/u);
  expect(right.text).not.toContain("overflows");
});
