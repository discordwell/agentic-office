// A row of totals over the last of a column's blocks is not named as unlike its column, three times for its three
// totals: where its rows hold one formula and the rows above hold others it is those rows' total, and nothing is said.
// A row of totals that leaves out rows like those it takes is said once.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook of these lines, saved: the receipt's lines. */
async function saved(lines: string): Promise<string[]> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Looms.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), lines);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text.split("\n");
}

it("says nothing of a total over the last block's rows, whose formula the rows above do not hold", async () => {
  const said = await saved(`1 | Year | Wool | Flax | Silk
2 | Hired 2041 | 410 | 380 | 295
3 | Hired 2042 | 425 | 391 | 310
4 | Bought 2041 | 390 | 402 | 201
5 | Bought 2042 | 120 | 98 | 87
6 | Saved 2041 | =B2-B4 | =C2-C4 | =D2-D4
7 | Saved 2042 | =B3-B5 | =C3-C5 | =D3-D5
8 | Total saved | =SUM(B6:B7) | =SUM(C6:C7) | =SUM(D6:D7)
`);
  expect(said.filter((l) => /unlike|covers|leaves out/u.test(l))).toEqual([]);
});

it("says once that a row of totals leaves out rows like those it takes", async () => {
  const said = await saved(`1 | Loom | Wool | Flax | Silk
2 | Attic | 41 | 38 | 29
3 | Barn | 42 | 39 | 31
4 | Cellar | 39 | 40 | 20
5 | Dairy | 12 | 9 | 8
6 | Total | =SUM(B2:B4) | =SUM(C2:C4) | =SUM(D2:D4)
`);
  expect(said.filter((l) => /unlike|covers|leaves out/u.test(l))).toEqual([
    "- a total leaves out rows above it: Sheet1!B6 covers B2:B4, not B2:B5, and C6, D6 likewise",
  ]);
});
