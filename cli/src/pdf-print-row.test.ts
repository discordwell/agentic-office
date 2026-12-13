// A printed note set beside a line of text or a table's row keeps to that row: one whose box runs down past it beside
// the next row, which a reader may take it to be about, is named by a ⚑ on its line of the receipt, with the fix. A
// note that keeps to its row takes none.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** A budget printout's rows in 11 pt, 14 points apart, each running most of the way across a Letter page. */
const ROWS = [
  "Hall hire for the spring fair, with chairs, tables, the stage and the kitchen  400",
  "Bunting, banners and signs for the green, the gate and the car park entrance  120",
  "Tea urns, cups, saucers, spoons, milk and sugar for the stall in the barn  85",
  "Raffle prizes from the shops on the high street and the farm by the river  60",
  "First aid kit, hand gel, gloves, bin bags and a spare roll of tape for signs  45",
  "Printing of posters and leaflets for the library, the school and the post office  70",
];
const sheet = (): Uint8Array =>
  letterPage(ROWS.map((r, i) => `0 g BT /F1 11 Tf 72 ${700 - 14 * i} Td (${r}) Tj ET`));

/** The receipt's line for each new note, by the words it is on. */
const lineOn = (receipt: string, on: string): string =>
  receipt.split("\n").find((l) => l.startsWith("notes.md") && l.includes(`on "${on}`)) ?? "";

it("names with a ⚑ a printed note whose box runs past its row beside the next, and not one that keeps to it", async () => {
  const file = written("Fair budget.pdf", sheet());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    'printed on page 1 "Bunting, banners": Squared up by cheque on the day of the fair; the receipt is kept in the box file.',
    'printed on page 1 "Printing of posters": Squared up.',
  ]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const long = lineOn(saved.text, "Bunting, banners");
  const short = lineOn(saved.text, "Printing of posters");
  expect({ long: long.includes("⚑ it runs past its row"), short: short.includes("⚑") }).toEqual({
    long: true,
    short: false,
  });
});
