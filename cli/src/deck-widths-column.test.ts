// A deck table's `widths` count the columns the save leaves: written in the save that adds a column, three widths set
// the three columns, and a count that matches neither is refused naming the columns the rows give.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide: a title and a table of two columns, 4.25 in each. */
const ferries = (): Uint8Array =>
  writePptx({
    title: "Ferries",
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
            body: { paras: [{ runs: [{ text: "Crossings" }] }] },
          },
          {
            kind: "table",
            name: "Table 2",
            box: box(1, 1.8, 8.5, 1.5),
            rows: [
              ["Route", "Fare"],
              ["Jetty to isle", "£4"],
              ["Isle to point", "£3"],
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** Slide 1 with a third column added to each row and the table line's widths set to `widths`. */
function withColumn(file: string, widths: string): void {
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8")
    .replace(/widths [0-9., ]+ in/u, widths)
    .replace(/(\| \{[a-z0-9]+\} Fare) \|/u, "$1 | Sailings |")
    .replace(/(\| \{[a-z0-9]+\} £4) \|/u, "$1 | 6 |")
    .replace(/(\| \{[a-z0-9]+\} £3) \|/u, "$1 | 4 |");
  writeFileSync(path, text);
}

it("sets three widths in the save that adds the third column", async () => {
  const file = written("Ferries.pptx", ferries());
  await ao("open", file);
  withColumn(file, "widths 4.00, 2.50, 2.00 in");
  const saved = await ao("save", file);
  const table = (await reread(file, 1)).split("\n").find((l) => / table 3 × 3 /u.test(l)) ?? "";
  expect({
    exit: saved.exit,
    refused: saved.text.includes("is not 2 widths"),
    widths: /widths 4\.00, 2\.50, 2\.00 in/u.test(table),
  }).toEqual({ exit: 0, refused: false, widths: true });
});

it("refuses widths that match no count of the table's columns, naming the columns its rows give", async () => {
  const file = written("Ferries.pptx", ferries());
  await ao("open", file);
  withColumn(file, "widths 4.00, 4.50 in");
  const saved = await ao("save", file);
  expect(saved.text).toContain('not written: "widths 4.00, 4.50 in" is not 3 widths');
});
