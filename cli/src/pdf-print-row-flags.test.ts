// A printed note beside a full table row goes to the margin level with its row. The receipt's ⚑ marks what a reader
// may misread: a note that runs down beside the next row; not one level with its own row, however far across.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const COLS = [55, 100, 300, 380, 470];
const ITEMS = [
  "quill sharpening and nib trimming",
  "gate hinges and latches, all yards",
  "pond dredging and silt carting",
  "hedge laying along the long lane",
  "well cover timbers and new chain",
  "weather vane cleaning and oiling",
];

/** A ruled table of 12 pt rows in 8 pt type whose item column is full, as a spreadsheet prints. */
const LEDGER = letterPage([
  "0.1 w 0 0 0 RG",
  ...ITEMS.flatMap((item, r) => {
    const y = 700 - 12 * r;
    return [
      `BT /F1 8 Tf 56.5 ${y - 9} Td (T${410 + 10 * r}) Tj ET`,
      `BT /F1 8 Tf 101.5 ${y - 9} Td (${item}) Tj ET`,
      `BT /F1 8 Tf 340 ${y - 9} Td (${40 + 7 * r},000) Tj ET`,
      `BT /F1 8 Tf 430 ${y - 9} Td (${11 + r},400) Tj ET`,
      `${COLS[0]} ${y - 12} m ${COLS.at(-1)} ${y - 12} l S`,
    ];
  }),
  `${COLS[0]} 700 m ${COLS.at(-1)} 700 l S`,
  ...COLS.map((x) => `${x} 700 m ${x} ${700 - 12 * ITEMS.length} l S`),
]);

const saved = async (note: string): Promise<string> => {
  const file = written("Tithe.pdf", LEDGER);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`printed in red on page 1 "T420": ${note}`]);
  return (await runAo(["save", file], {})).text;
};

it("flags no distance for a note level with its own row in the margin", async () => {
  const said = await saved("over by 13%.");
  expect(said).toMatch(/in the margin, \d+\.\d in away, at [\d.]+ pt on one line, level with "T420/u);
  expect(said).not.toContain("⚑");
});
