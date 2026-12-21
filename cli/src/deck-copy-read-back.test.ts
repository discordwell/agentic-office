// A card written as a copy of the card above it is read back from the saved file, a paragraph at a time: bold on other
// words than the copied paragraph's, a deeper level and a bullet are written on the copy too, and a paragraph that is
// not written is named, with its words left on the copy's own line for it and nowhere else. A save that copies a slide
// too writes what each asks, and says a line of another slide it refuses once.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const run = (text: string, bold = false): GRun => (bold ? { text, bold } : { text });
const THEME = {
  name: "Office",
  colors: {
    ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
    ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};

/** One slide with a card at x 1.00 y 2.00 in, a paragraph for each of `paras`. */
function cardDeck(paras: readonly (readonly GRun[])[]): string {
  const pieces: GPiece[] = [
    { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [run("Bobbins")] }] } },
    {
      ...{ kind: "shape", name: "Card 2", geom: "roundRect", box: box(1, 2, 3.6, 1.8) },
      ...{ fill: { rgb: "F2E6D9" }, body: { paras: paras.map((runs) => ({ runs: [...runs] })) } },
    },
  ];
  const slides = [{ layout: "Title Only" as const, pieces }];
  return written(
    "Bobbins.pptx",
    writePptx({ title: "Bobbins", theme: THEME, sectionTitleSize: 40, charts: [], media: [], slides }),
  );
}

const COPY = "rounded rectangle · x 6.00 y 2.00 w 3.60 h 1.80";
/** The lines under the card at x 6.00 in, each without its anchor. */
const copyIn = (slide: string): string[] => {
  const lines = slide.split("\n");
  const from = lines.findIndex((l) => l.includes(COPY));
  const to = lines.findIndex((l, i) => i > from && !l.startsWith("  "));
  return lines
    .slice(from + 1, to)
    .filter((l) => !l.trimStart().startsWith("⚑"))
    .map((l) => l.replace(/\{[a-z0-9]+\} /u, ""));
};

it.each([
  ["bold on other words", ["Dyed blue", "Spun **sixty** reels"]],
  ["a longer bold run", ["Dyed blue", "**Spun reels** sixty"]],
  ["bold on wholly new words", ["Dyed blue", "**Dyed** on hooks"]],
  ["a deeper level", ["Dyed blue", "  **Spun** forty reels"]],
  ["a bullet", ["Dyed blue", "• **Spun** forty reels"]],
])("writes %s as the copied card's line asks", async (_, asked) => {
  const file = cardDeck([[run("Dyed red")], [run("Spun", true), run(" forty reels")]]);
  await ao("open", file);
  pieceAdded(file, 1, [COPY, ...asked.map((l) => `  ${l}`)].join("\n"));
  const saved = await ao("save", file);
  expect(copyIn(await reread(file, 1)), saved.text).toEqual(asked.map((l) => `  ${l}`));
  expect(saved.exit, saved.text).toBe(0);
  expect((await ao("save", file)).text).toContain("Nothing to save: ");
});

it("names a copied card's paragraph that is not written, and writes it once its line is mended", async () => {
  const file = cardDeck(["Dyed red", "Two reels", "Dyed on hooks"].map((t) => [run(t)]));
  await ao("open", file);
  pieceAdded(file, 1, `${COPY}\n  Dyed blue\n  Two <span> spools\n  Dyed on nails`);
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(1);
  expect(saved.text).toMatch(/its paragraph 2 set to "Two <span> spools"\. Not written, so the copy holds .*"Two reels" there: /u);
  expect(copyIn(await reread(file, 1))).toEqual(["  Dyed blue", "  Two reels", "  Dyed on nails"]);
  expect(copyIn(readFileSync(slidePath(file, 1), "utf8"))).toEqual([
    ...["  Dyed blue", "  Two <span> spools", "  Dyed on nails"],
  ]);
  edit(file, 1, /Two <span> spools/u, (l) => l.replace("<span> ", ""));
  const mended = await ao("save", file);
  expect(mended.exit, mended.text).toBe(0);
  expect(copyIn(await reread(file, 1))).toEqual(["  Dyed blue", "  Two spools", "  Dyed on nails"]);
});

it("writes a copied card's bold and a copied slide's new line in one save, and says a refused line once", async () => {
  const file = cardDeck([[run("Dyed red")], [run("Spun", true), run(" forty reels")]]);
  await ao("open", file);
  const path = slidePath(file, 1);
  const slide = readFileSync(path, "utf8");
  const more = slide.replace(/^( *\{[a-z0-9]+\} )\*\*Spun\*\* forty reels$/mu, "$&\n  Wound by hand");
  expect(more).not.toBe(slide);
  writeFileSync(join(`${file}.ao`, "slides", "01b.md"), more);
  writeFileSync(join(`${file}.ao`, "slides", "01c.md"), '# slide · layout "Title Only"\ntitle: Reels\nsubtitle: Wound twice\n');
  pieceAdded(file, 1, `${COPY}\n  Dyed blue\n  Spun **sixty** reels`);
  const saved = await ao("save", file);
  expect(copyIn(await reread(file, 1)), saved.text).toEqual(["  Dyed blue", "  Spun **sixty** reels"]);
  expect(await reread(file, 2)).toMatch(/^ +\{[a-z0-9]+\} Wound by hand$/mu);
  expect(saved.text.split("\n").filter((l) => l.includes("not written: "))).toHaveLength(1);
  expect(saved.exit).toBe(1);
});

it("names a copied card that is not added once, and says nothing of what the copy holds", async () => {
  const file = cardDeck([[run("Dyed red")], [run("Two reels")]]);
  await ao("open", file);
  pieceAdded(file, 1, `${COPY.replace("x 6.00", "x 20.00")}\n  Dyed blue\n  Two spools`);
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: saved.text.split("\n").filter((l) => l.includes(". Not written")) }).toEqual({
    exit: 1,
    said: [expect.stringMatching(/ would sit wholly off the slide, /u)],
  });
});
