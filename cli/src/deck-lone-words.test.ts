// A box a save makes or narrows keeps its lines whole: where a paragraph of four words or more newly ends on a line of
// one or two words, as cards narrowed to take one more do, a ⚑ under its piece names the words, and the receipt lists
// it among the new ⚑. A box the save leaves as it was, or narrows without such a break, takes none; a title is
// title_break's.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const card = (name: string, x: number, y: number, w: number, text: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, w, 1.2),
  body: { paras: [{ runs: [{ text, size: 18 }] }] },
});

/**
 * One slide of three cards 4 in wide in a row, each a sentence on one line at 18 pt, and a fourth box 2.6 in wide whose
 * sentence already wraps.
 */
const couriers = (): Uint8Array =>
  writePptx({
    title: "Couriers",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Plans" }] }] },
          },
          card("Card 1", 0.5, 2, 4, "Up to 500 parcels each week"),
          card("Card 2", 4.7, 2, 4, "Free depot collection on Fridays"),
          card("Card 3", 8.9, 2, 4, "Two vans"),
          card("Card 4", 0.5, 4.5, 2.6, "Up to 500 parcels each week"),
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** The ⚑ lines under the piece whose line holds `words` (the first such piece below line `from`). */
function flagsUnder(text: string, words: string, from = 0): string[] {
  const lines = text.split("\n");
  const at = lines.findIndex(
    (l, i) => i >= from && /^\{[a-z0-9]+\} /u.test(l) && l.includes(words),
  );
  if (at < 0) return [];
  const end = lines.findIndex((l, i) => i > at && /^\S/u.test(l));
  return lines.slice(at + 1, end < 0 ? undefined : end).filter((l) => l.trim().startsWith("⚑"));
}

it("names the words a box the save narrows leaves alone on a line, and none on a box it keeps or that stays whole", async () => {
  const file = written("Couriers.pptx", couriers());
  await ao("open", file);
  const path = slidePath(file, 1);
  const opened = readFileSync(path, "utf8");
  // The three cards of the row narrowed to 2.60 in; the fourth box left as it was.
  writeFileSync(path, opened.replace(/ w 4\.00 h /gu, " w 2.60 h "));
  const saved = await ao("save", file);
  const now = readFileSync(path, "utf8");
  const fourth = now.split("\n").findIndex((l) => l.includes("x 0.50 y 4.50"));
  const first = flagsUnder(now, "Up to 500 parcels each week");
  expect({
    exit: saved.exit,
    first: first.some((l) => /leaves "(?:each )?week" alone on its last line/u.test(l)),
    second: flagsUnder(now, "Free depot collection on Fridays").some((l) =>
      / alone on its last line/u.test(l),
    ),
    third: flagsUnder(now, "Two vans").length,
    fourth: flagsUnder(now, "Up to 500 parcels each week", fourth).length,
    receipt: /New ⚑ on the slides this save changed:[\s\S]*alone on its last line/u.test(
      saved.text,
    ),
    atOpen: flagsUnder(opened, "Up to 500 parcels each week", 0).length,
  }).toEqual({
    exit: 0,
    first: true,
    second: true,
    third: 0,
    fourth: 0,
    receipt: true,
    atOpen: 0,
  });
});

it("asks for no fewer words where a narrowed box leaves words alone, since they may be the person's", async () => {
  const file = written("Couriers again.pptx", couriers());
  await ao("open", file);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/ w 4\.00 h /gu, " w 2.60 h "));
  await ao("save", file);
  const alone = readFileSync(path, "utf8")
    .split("\n")
    .filter((l) => l.includes("alone on its last line"));
  expect({ named: alone.length > 0, cut: alone.filter((l) => /fewer words/u.test(l)) }).toEqual({
    named: true,
    cut: [],
  });
});
