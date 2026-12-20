// A save that narrows a table's column until a cell that took one line takes more names that cell with a ⚑, as it
// names a cell whose new words wrap: the wrap is the save's, though no word of the cell changed. A column narrowed
// with every cell still on one line takes none.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = "Reach (leagues)";
const WRAP = "every other cell of its column takes one";

/** One slide: a table of four columns 2.88 in wide, each cell on one line. */
const reaches = (): Uint8Array =>
  writePptx({
    title: "Towrope reaches",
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
            body: { paras: [{ runs: [{ text: "The towrope reaches" }] }] },
          },
          {
            kind: "table",
            name: "Table 2",
            box: box(0.9, 1.7, 11.52, 1.5),
            rows: [
              ["Run", HEAD, "Lighters", "Load"],
              ["Run 3", "14.2", "3", "193.1"],
              ["Run 7", "18.9", "4", "225.3"],
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** The deck opened, its table's widths set to `widths` and saved: the receipt and the slide's file after. */
async function resized(name: string, widths: string): Promise<{ said: string; now: string }> {
  const file = written(name, reaches());
  await ao("open", file);
  const path = slidePath(file, 1);
  const opened = readFileSync(path, "utf8");
  expect(opened).toMatch(/ · widths 2\.88, 2\.88, 2\.88, 2\.88 in\b/u);
  expect(opened).not.toContain(WRAP);
  writeFileSync(path, opened.replace("widths 2.88, 2.88, 2.88, 2.88 in", `widths ${widths} in`));
  const s = await ao("save", file);
  expect(s.text).toContain(`columns set to ${widths} in`);
  return { said: s.text, now: readFileSync(path, "utf8") };
}

it("names a cell its narrowed column makes take more than one line", async () => {
  const { said, now } = await resized("Towrope reaches.pptx", "4.50, 1.10, 3.00, 2.92");
  const flag = new RegExp(`⚑ cell \\{[a-z0-9]+\\} "Reach \\(leagues\\)" takes [2-9] lines where ${WRAP}`, "u");
  expect({ said: flag.test(said), now: flag.test(now) }).toEqual({ said: true, now: true });
});

it("names no cell where the narrowed column keeps each on one line", async () => {
  const { said, now } = await resized("Towrope reaches two.pptx", "3.50, 2.26, 2.88, 2.88");
  expect([said, now].map((t) => t.includes(WRAP))).toEqual([false, false]);
});
