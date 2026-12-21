// Two boxes one over the other at ao open, then a save that deepens the overlap: by a move of the front box across
// the side that cleared it, or by a move of the box behind. The save says how much worse it made the overlap and
// lists it among the faults new or worse since ao open, never "No fault new".
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const note = (name: string, x: number, y: number, text: string, fill: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, 3, 1),
  fill: { rgb: fill },
  body: { paras: [{ runs: [{ text, size: 16 }] }], autofit: "none" },
});

/** One slide: a box at x 2.00 y 3.00 and one in front of it at x 4.70 y 3.50, each 3.00 x 1.00 in: 0.30 x 0.50 in over. */
const deck = (): Uint8Array =>
  writePptx({
    title: "Weir notes",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "1F5C8A",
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
            body: { paras: [{ runs: [{ text: "Weir notes" }] }] },
          },
          note("behind", 2, 3, "Sluice greased", "DDE8F0"),
          note("front", 4.7, 3.5, "Boards stacked", "F0E4D0"),
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** The deck opened, one box's line moved from `from` to `to`, saved: the save's text. */
async function moved(name: string, from: string, to: string): Promise<string> {
  const file = written(name, deck());
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, new RegExp(` ${from.replaceAll(".", "\\.")} `, "u"), (l) => l.replace(` ${from} `, ` ${to} `));
  return (await ao("save", file)).text;
}

const WORSE =
  /overlapping it by 0\.90 × 0\.50 in; moving it down 0\.50 in clears it \(this save made it 0\.20 in worse: 0\.30 in cleared it before\)$/mu;
const SINCE_OPEN =
  /^Faults new since ao open that the file still has[^\n]*\n- [^\n]*overlapping it by 0\.90 × 0\.50 in[^\n]*\(0\.20 in worse than at ao open\)$/mu;

it("says a move of the front box across the side that cleared it made the overlap worse", async () => {
  const text = await moved("Weir notes.pptx", "x 4.70 y 3.50", "x 4.10 y 3.50");
  expect(text).toMatch(WORSE);
  expect(text).toMatch(SINCE_OPEN);
  expect(text).not.toMatch(/No fault new since ao open/u);
});

it("says a move of the box behind made the overlap worse", async () => {
  const text = await moved("Weir notes two.pptx", "x 2.00 y 3.00", "x 2.60 y 3.00");
  expect(text).toMatch(WORSE);
  expect(text).toMatch(SINCE_OPEN);
});
