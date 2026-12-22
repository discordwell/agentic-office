// A new slide's placeholder table line, written with anchors the deck does not have as a copied line is, keeps the
// `widths … in` and `text N pt` it names, as a new table line does; widths not one a column, or a size that is no size,
// are refused naming the form, the line kept with its rows.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ROWS = ["  | Tallies | Grebe | Coot |", "  | Dusk | 4 | 2 |", "  | Rushes | 5 | 3 |"];

/** A new deck whose slide 2 is a new file of these lines; the save's receipt and the slide's file after it. */
async function saved(
  name: string,
  lines: readonly string[],
): Promise<{ text: string; slide: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
  const { text } = await ao("save", file);
  return { text, slide: readFileSync(slidePath(file, 2), "utf8") };
}

const head = [
  '# slide · layout "Title and Content"',
  "{qa1bc2} title · x 0.92 y 0.40 w 11.50 h 1.45 · fits: Reedmere tallies",
];
const table = (facts: string): string =>
  `{qa1bc6} content · table 3 × 3 · x 0.92 y 2.00 w 7.00 h 1.80 · ${facts}`;

it("writes a new slide's placeholder table at the widths and size its line names", async () => {
  const { slide } = await saved("Reedmere tallies.pptx", [
    ...head,
    table("widths 3.00, 2.00, 2.00 in · text 12 pt"),
    ...ROWS,
  ]);
  expect(slide).toMatch(
    /\} content · table 3 × 3 · .* · text 12 pt · widths 3\.00, 2\.00, 2\.00 in\n/u,
  );
});

it("refuses widths that are not one a column, keeping the table's rows under its line", async () => {
  const { text, slide } = await saved("Reedmere rushes.pptx", [
    ...head,
    table("widths 3.00, 2.00 in"),
    ...ROWS,
  ]);
  expect({
    told: text.includes('"widths 3.00, 2.00 in" is not 3 widths: write one width in inches a column'),
    kept: slide.includes(`${table("widths 3.00, 2.00 in")}\n${ROWS.join("\n")}\n`),
  }).toEqual({ told: true, kept: true });
});

it("keeps a new table's rows under its line when its size is refused", async () => {
  const lines = [
    '# slide · layout "Title Only"',
    "title: Reedmere grebes",
    "table · text 12 tall",
    ...ROWS,
  ];
  const { text, slide } = await saved("Reedmere grebes.pptx", lines);
  expect({
    told: text.includes('"text 12 tall" is no text size'),
    kept: slide.includes(`table · text 12 tall\n${ROWS.join("\n")}\n`),
  }).toEqual({ told: true, kept: true });
});
