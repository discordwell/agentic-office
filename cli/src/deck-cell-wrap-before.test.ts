// A table cell that already took two lines before the save, at its column's width, takes no ⚑ for its length when a
// save changes one of its words, as a paragraph that wrapped before takes none: the wrap is the deck's, not the save's.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = "Average load carried per barge (furlongs)";

/** One slide: a table of barge runs whose last header cell takes two lines in its narrow column. */
const runs = (): Uint8Array =>
  writePptx({
    title: "Barge runs",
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
            body: { paras: [{ runs: [{ text: "The barge runs" }] }] },
          },
          {
            kind: "table",
            name: "Table 2",
            box: box(0.9, 1.7, 9.0, 2.0),
            rows: [
              ["Run", "Barges", HEAD],
              ["Run 3", "3", "193.1"],
              ["Run 7", "4", "225.3"],
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

it("names no ⚑ for a cell that took two lines before a save changed one of its words", async () => {
  const file = written("Barge runs.pptx", runs());
  await ao("open", file);
  const path = slidePath(file, 1);
  const opened = readFileSync(path, "utf8");
  expect(opened).toContain(HEAD);
  writeFileSync(path, opened.replace(HEAD, HEAD.replace("furlongs", "chains")));
  const s = await ao("save", file);
  const now = readFileSync(path, "utf8");
  expect({
    edited: now.includes("(chains)"),
    table: /\{[a-z0-9]+\} table 3 × 3 · x 0\.90 y 1\.70 w 9\.00 h \d/u.test(now),
    flags: [s.text, now].map((t) => t.includes("every other cell of its column takes one")),
  }).toEqual({ edited: true, table: true, flags: [false, false] });
});
