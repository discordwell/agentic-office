// A row of totals over the last of a column's blocks is not named as unlike its column, three times for its three
// totals: where its rows hold one formula and the rows above hold others it is those rows' total, and nothing is said.
// Nor of one whose rows part a line above them, or stand apart from the rows above, under a blank row or a heading.
// A row of totals that leaves out rows like those it takes is said once.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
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

/** What the receipt says of a total over part of its rows. */
const remarks = async (lines: string): Promise<string[]> =>
  (await saved(lines)).filter((l) => /unlike|covers|leaves out/u.test(l));

describe("a total of the rows right above it", () => {
  it("is right where a row it takes is what two lines above differ by, or come to multiplied, and not where one is a share of a line", async () => {
    const barn = (third: string): string => `1 | Barn | June
2 | Bales in hand | 400
3 | Bales left | 380
4 | Moved | ${third}
5 | Twine | 200
6 | Fuel | 90
7 | Total | =SUM(B4:B6)
`;
    for (const right of ["=B2-B3", "=B2*B3", "=ROUND(B3-B2, 2)"]) expect(await remarks(barn(right))).toEqual([]);
    for (const short of ["20", "=B2*0.1", "=(B2+B3)*0.1"]) expect(await remarks(barn(short))).toEqual(["- a total leaves out rows above it: Sheet1!B7 covers B4:B6, not B2:B6"]);
  });

  it("is right where they part a line higher up, whose share each is given", async () => {
    const rows = `1 | Reply | Count | Share
2 | Answered | 40
3 | Not asked | 12
4 | By letter | 25 | =B4/$B$2
5 | By phone | 14 | =B5/$B$2
6 | Total | =SUM(B4:B5) | =SUM(C4:C5)
`;
    expect(await remarks(rows)).toEqual([]);
  });

  it("is right where they add up to a line higher up, or to all of those", async () => {
    const rows = (answered: number, asked: number): string => `1 | Reply | Count
2 | Answered | ${answered}
3 | Not asked | ${asked}
4 | By letter | 25
5 | By phone | 15
6 | Total | =SUM(B4:B5)
`;
    expect(await remarks(rows(40, 12))).toEqual([]);
    expect(await remarks(rows(28, 12))).toEqual([]);
    expect(await remarks(rows(41, 12))).toEqual(["- a total leaves out rows above it: Sheet1!B6 covers B4:B5, not B2:B5"]);
  });

  it("is right for the whole row of totals where it is for one of them", async () => {
    const rows = `1 | Reply | Count | Hours
2 | Answered | 40 | 9
3 | Not asked | 12 | 4
4 | By letter | 25 | 3
5 | By phone | 15 | 2
6 | Total | =SUM(B4:B5) | =SUM(C4:C5)
`;
    expect(await remarks(rows)).toEqual([]);
  });

  it("is right where a blank row parts them from the rows above", async () => {
    const rows = `1 | Loom | Yards
2 | Attic | 41
3 | Barn | 42
5 | Cellar | 39
6 | Dairy | 12
7 | Total | =SUM(B5:B6)
`;
    expect(await remarks(rows)).toEqual([]);
  });

  it("is named where it begins a row late", async () => {
    const rows = `1 | Loom | Yards
2 | Attic | 41
3 | Barn | 42
4 | Cellar | 39
5 | Total | =SUM(B3:B4)
`;
    expect(await remarks(rows)).toEqual(["- a total leaves out rows above it: Sheet1!B5 covers B3:B4, not B2:B4"]);
  });
});
