// The receipt of a save of hundreds of like changes says how many, by slide or by page, and is read at once: it lists
// the first few in full, and every line that was not written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const crate = (slide: number, k: number): GPiece => ({
  kind: "shape",
  name: `Crate ${k}`,
  geom: "rect",
  box: box(0.6 + 3 * k, 2, 2.6, 1.2),
  body: { paras: [{ runs: [{ text: `Crate ${slide}.${k}`, size: 14 }] }] },
});

it("counts a deck's changes by slide, and lists in full the first few and each not written", async () => {
  const slides = Array.from({ length: 30 }, (_, s) => ({
    layout: "Title Only" as const,
    pieces: [titleOf(`Stall ${s + 1}`), ...[0, 1, 2, 3].map((k) => crate(s + 1, k))],
  }));
  const file = written("market.pptx", smallDeck("Market", slides));
  expect((await ao("open", file)).exit).toBe(0);
  for (let n = 1; n <= slides.length; n++) {
    const path = slidePath(file, n);
    const now = readFileSync(path, "utf8").replace(/\bCrate (\d+\.\d)/gu, "Basket $1");
    if (n === 9) continue;
    writeFileSync(path, n === 17 ? `${now.trimEnd()}\nwobble · x 1.00 y 5.00 w 2.00 h 1.00: Awning\n` : now);
  }
  const { text } = await ao("save", file);
  const lines = text.split("\n");
  expect(lines[0]).toMatch(/^Saved market\.pptx: 116 changes written, \d+ not\.$/u);
  expect(lines.filter((l) => /"Crate \d+\.\d" → "Basket/u.test(l))).toHaveLength(12);
  expect(lines).toContainEqual(
    expect.stringMatching(
      /^- and 104 more, each as the folder now shows it: 4 in each of slides\/04-\w+\.md to slides\/08-\w+\.md, 5 slides; 4 in each of slides\/10-\w+\.md to slides\/30-\w+\.md, 21 slides$/u,
    ),
  );
  expect(text).toMatch(/^- slides\/17-\w+\.md line \d+: not written: /mu);
});

it("says once of a fact that holds of slide after slide which they are", async () => {
  const slides = Array.from({ length: 3 }, (_, s) => ({ layout: "Title Only" as const, pieces: [titleOf(`Stall ${s + 1}`), crate(s + 1, 0)] }));
  const file = written("market.pptx", smallDeck("Market", slides));
  expect((await ao("open", file)).exit).toBe(0);
  const first = readFileSync(slidePath(file, 1), "utf8");
  for (let n = 10; n < 60; n++)
    writeFileSync(join(`${file}.ao`, "slides", `01b${n}.md`), first.replace("Stall 1", `Stall ${n}`));
  const { text } = await ao("save", file);
  // The offered lines of the first few differ from the others', so they are two runs, not fifty lines.
  expect(text.match(/ with no ink below its pieces /gu)?.length).toBeLessThan(4);
  expect(text).toMatch(/^- slides\/02-\w+\.md to slides\/\d+-\w+\.md, \d+ slides, each: /mu);
  expect(text).toMatch(/ to slides\/51-\w+\.md, \d+ slides, each: /u);
  expect(text).toMatch(/^The slides' files now: 53, slides\/01-\w+\.md to slides\/53-\w+\.md, /mu);
});

it("counts a PDF's notes added alike by page, and lists in full one that is not", async () => {
  const rows = Array.from({ length: 40 }, (_, k) => `0 g BT /F1 10 Tf 72 ${740 - 16 * k} Td (Berth ${k + 1} is let to nobody) Tj ET`);
  const file = written("berths.pdf", letterPage(rows));
  expect((await ao("open", file)).exit).toBe(0);
  addNotes(file, [
    ...rows.map((_, k) => `on page 1 "Berth ${k + 1} is": Ask the harbour office about ${k + 1}.`),
    'on page 1 "Berth 77 is": There is none.',
  ]);
  const { text } = await ao("save", file);
  expect(text).toMatch(/^Saved berths\.pdf: 40 notes, /mu);
  expect(text.match(/^notes\.md line \d+: a note added on page 1/gmu)).toHaveLength(12);
  expect(text).toMatch(/^notes\.md: 28 more added like these, on page 1, each as notes\.md now shows it$/mu);
  expect(text).toMatch(/Berth 77 is/u);
});
