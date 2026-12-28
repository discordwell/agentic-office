// A cell under merged cells shows nothing: the merge shows its first cell alone. A line that fills such a cell is
// refused by that reason, with the cell to write instead, and the other lines of the save are written, one on the
// merge's first cell among them. A cell under a merge that holds what the first cell does is written there, and the
// receipt says so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Larder": three crocks with their shelf, one merged cell over two of them, and a merged line under all. */
function larder(): XSheet {
  const s = new XSheet("Larder");
  s.line(1, 1, ["Crock", "Held", "Shelf"].map((v) => ({ v })));
  for (let r = 2; r <= 4; r++) s.line(r, 1, [{ v: `Cruet ${r - 1}` }, { v: r }, { v: "Upper" }]);
  s.line(6, 1, [{ v: "Stock on the upper shelf" }]);
  s.merges.push("C2:C3", "A6:C6");
  return s;
}

/** Saves the sheet's file as `change` leaves it: the exit, the receipt and the text of each saved cell. */
async function saved(
  change: (t: string) => string,
): Promise<{ exit: number; receipt: string; cell: (row: number, col: number) => string }> {
  const file = bookFile("Larder.xlsx", [larder()]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Larder.md");
  const was = readFileSync(path, "utf8");
  const now = change(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const r = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets[0]?.cells;
  const cell = (row: number, col: number): string => {
    const input = cells?.get(row, col)?.input;
    return input?.kind === "text" ? input.s : (input?.kind ?? "empty");
  };
  return { exit: r.exit, receipt: r.text, cell };
}

it("says a cell is under a merge and which cell shows, and writes the save's other lines", async () => {
  const { exit, receipt, cell } = await saved((t) =>
    `${t.replace("A6: Stock on the upper shelf", "A6: Stock on both shelves")}B6: Counted weekly\n`,
  );
  expect(exit).toBe(1);
  expect(receipt).toContain(
    "Larder!B6 is under the merged cells A6:C6, which show only what A6 holds: write it in A6, or in a cell outside them",
  );
  expect(receipt).not.toContain("not the value the line was read against");
  expect(cell(6, 1)).toBe("Stock on both shelves");
  expect(cell(6, 2)).toBe("empty");
});

it("says so for a formula filled over cells of the merge", async () => {
  const { exit, receipt } = await saved((t) => `${t}B6:C6: =B4*2\n`);
  expect(exit).toBe(1);
  expect(receipt).toContain("Larder!B6:C6 covers part of the merged cells Larder!A6:C6, which show only what A6 holds");
});

it("writes a new value of a cell the merge covers in the cell that shows, and says so", async () => {
  const { exit, receipt, cell } = await saved((t) => t.replace(/^3 \| Cruet 2 \|(.*)\| Upper$/mu, "3 | Cruet 2 |$1| Lower"));
  expect(exit).toBe(0);
  expect(cell(2, 3)).toBe("Lower");
  expect(receipt).toContain(
    "Larder!C3 is under the merged cells Larder!C2:C3, which show only what Larder!C2 holds: written there",
  );
});
