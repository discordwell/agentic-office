// A piece's line that ends at the colon after its facts has its words on the lines below it: a new text box takes them
// as its paragraphs and its last fact without the colon, whichever fact that is, and a box that stands keeps its look
// when its words are put under its line. A new box with no words after the colon or below it is told to give them.
import { readFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "1C1C1C",
    lt1: "FFFFFF",
    dk2: "23404A",
    lt2: "EEEEEE",
    accent1: "2B6F5E",
    accent2: "C46A1B",
    accent3: "777777",
    accent4: "5A4B8A",
    accent5: "A33B3B",
    accent6: "3B7DA3",
    hlink: "0563C1",
    folHlink: "954F72",
  },
  major: "Cambria",
  minor: "Calibri",
} as const;

/** An opened deck of one slide: a title and one line of 24 pt accent words in a text box. */
async function lantern(): Promise<string> {
  const file = written(
    "Tallow.pptx",
    writePptx({
      title: "Tallow",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [{ text: "Tallow stall" }] }] } },
            {
              kind: "shape",
              name: "TextBox 2",
              textBox: true,
              box: box(0.9, 2.1, 11.5, 1.2),
              body: { paras: [{ runs: [{ text: "Wicks trimmed", size: 24, color: { slot: "accent1" } }] }] },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    }),
  );
  await ao("open", file);
  return file;
}

const NEW = "text box · x 0.90 y 4.20 w 11.50 h 1.00";
const BELOW = "\n  Meet at the lychgate\n  Bring a jar";

it.each([
  ["its colours", `${NEW} · text 16 pt · words A33B3B on FFFFFF:${BELOW}`, "A33B3B|accent5"],
  ["its colours and a space", `${NEW} · text 16 pt · words A33B3B on FFFFFF: ${BELOW}`, "A33B3B|accent5"],
  ["its text size", `${NEW} · text 16 pt:${BELOW}`, "\\w+"],
])("writes a new text box whose words are below the colon after %s", async (_, lines, colour) => {
  const file = await lantern();
  pieceAdded(file, 1, lines);
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  expect(await reread(file, 1)).toMatch(
    new RegExp(
      `^\\{\\w+\\} text box · x 0\\.90 y 4\\.20 [^\\n]*text 16 pt(?: · words (?:${colour}) on \\w+)?\\n  \\{\\w+\\} Meet at the lychgate\\n  \\{\\w+\\} Bring a jar$`,
      "mu",
    ),
  );
});

it("adds a line to a box that stands whose words are put below its line's colon, and refuses nothing", async () => {
  const file = await lantern();
  edit(file, 1, /: Wicks trimmed$/u, (l) => l.replace(/ Wicks trimmed$/u, "\n  Wicks trimmed\n  Oil topped up"));
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  expect(save.text).not.toMatch(/not written/iu);
  expect(await reread(file, 1)).toMatch(/words accent1 on FFFFFF\n(?: +⚑ .*\n)* {2}\{\w+\} Wicks trimmed\n {2}\{\w+\} Oil topped up$/mu);
});

it.each([`${NEW}:`, `${NEW} · text 16 pt:`])("tells a new text box with no words to give them: %s", async (line) => {
  const file = await lantern();
  pieceAdded(file, 1, line);
  const before = readFileSync(file);
  const save = await ao("save", file);
  expect(save.exit).toBe(1);
  expect(save.text).toMatch(/line \d+: not written: a new text box gives its words, after its line's `: ` or on the lines under it/u);
  expect(readFileSync(file).equals(before)).toBe(true);
});
