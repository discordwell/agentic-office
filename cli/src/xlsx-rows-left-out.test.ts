// Rows a save adds beside a range a formula reads: each run of them that a total or a lookup leaves out is named with
// the range that takes it in, at either end of the range, from several inserts of one save and for cells typed under a
// list alike. A new section, a figure another total counts and a window of a column are named for none.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** A book of `lines`, saved, then `edit` made to its sheet's lines and saved: what that save said of rows left out. */
async function leftOut(lines: readonly string[], edit: (lines: string[]) => void): Promise<string[]> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Orchard.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(sheetOf(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const now = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  edit(now);
  writeFileSync(sheetOf(file), `${now.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text.split("\n").filter((l) => /(?:in no total|left out): /u.test(l));
}

/** `row` put under the sheet's row `n` as a `+ |` line. */
const under =
  (n: number, row: string) =>
  (lines: string[]): void => {
    const at = lines.findIndex((l) => l.startsWith(`${n} |`));
    expect(at).toBeGreaterThan(-1);
    lines.splice(at + 1, 0, `+ | ${row}`);
  };
const typed =
  (...cells: readonly string[]) =>
  (lines: string[]): void => {
    lines.push(...cells);
  };

/** Two sections, each with its total on its label's row above its trees. */
const HEADED = [
  "1 | Tree | Early | Late | Crates",
  "2 | North wall |  |  | =SUM(D3:D5)",
  "3 | Quince | 10 | 1 | =B3+C3",
  "4 | Medlar | 20 | 2 | =B4+C4",
  "5 | Damson | 30 | 3 | =B5+C5",
  "6 | South wall |  |  | =SUM(D7:D9)",
  "7 | Bullace | 10 | 1 | =B7+C7",
  "8 | Greengage | 20 | 2 | =B8+C8",
  "9 | Whitebeam | 30 | 3 | =B9+C9",
];
const LIST = ["1 | Tree | Crates", "2 | Quince | 4", "3 | Medlar | 5", "4 | Damson | 6"];

describe("rows put in at the ends of sections whose total stands above them", () => {
  it("names each of two in one save", async () => {
    const said = await leftOut(HEADED, (lines) => {
      under(9, "Hornbeam | 1 | 1")(lines);
      under(5, "Spruce | 2 | 2")(lines);
    });
    expect(said).toEqual([
      "- Sheet1 row 6 is in no total: D2 totals D3:D5, which ends right above it; to count it, make that D3:D6",
      "- Sheet1 row 11 is in no total: D7 totals D8:D10, which ends right above it; to count it, make that D8:D11",
    ]);
  });

  it("names one a SUBTOTAL of all the sections counts", async () => {
    const lines = HEADED.map((l) => l.replace("=SUM(", "=SUBTOTAL(9,")).concat("F1: =SUBTOTAL(9,D2:D40)");
    expect(await leftOut(lines, typed("10 | Hornbeam | 1 | 1 | 2"))).toEqual([
      "- Sheet1 row 10 is left out: D6 totals D7:D9, which ends right above it; to count it, make that D7:D10",
    ]);
  });

  it("names one put in first, right under the section's label", async () => {
    expect(await leftOut(HEADED, under(6, "Hornbeam | 1 | 1"))).toEqual([
      "- Sheet1 row 7 is in no total: D6 totals D8:D10, which starts right below it; to count it, make that D7:D10",
    ]);
  });
});

it("names a row put in right under the total of the section before", async () => {
  const totalsBelow = [
    "1 | Tree | Early | Late | Crates",
    "2 | Quince | 10 | 1 | =B2+C2",
    "3 | Medlar | 20 | 2 | =B3+C3",
    "4 | Damson | 30 | 3 | =B4+C4",
    "5 | North wall in all |  |  | =SUM(D2:D4)",
    "6 | Bullace | 10 | 1 | =B6+C6",
    "7 | Greengage | 20 | 2 | =B7+C7",
    "8 | Whitebeam | 30 | 3 | =B8+C8",
    "9 | South wall in all |  |  | =SUM(D6:D8)",
  ];
  expect(await leftOut(totalsBelow, under(5, "Hornbeam | 1 | 1"))).toEqual([
    "- Sheet1 row 6 is in no total: D10 totals D7:D9, which starts right below it; to count it, make that D6:D9",
  ]);
});

describe("cells typed right under a list", () => {
  it("are named with the totals above it over a part of it, a total the save mended left out, and counted by those over all of it", async () => {
    const lines = ["A1: Total", "B1: =SUM(B5:B6)", "C1: =MAX(B5:B6)", ...LIST.map((l, k) => l.replace(/^\d/u, String(k + 3)))];
    const [said] = await leftOut(lines, typed("A7: Hornbeam", "B7: 7"));
    expect(said).toBe(
      "- Sheet1 row 7 is in no total: B1 and C1 total B5:B6, which ends right above it; to count it, make that B5:B7",
    );
    const mended = await leftOut(lines, (now) => {
      typed("A7: Hornbeam", "B7: 7")(now);
      now[now.findIndex((l) => l.startsWith("B1:"))] = "B1: =SUM(B5:B7)";
    });
    expect(mended).toEqual([
      "- Sheet1 row 7 is left out: C1 totals B5:B6, which ends right above it; to count it, make that B5:B7",
    ]);
    const whole = lines.map((l) => l.replace("B5:B6", "B4:B6"));
    expect(await leftOut(whole, typed("A7: Hornbeam", "B7: 7"))).toEqual([]);
  });

  it("are named with every range of a formula that reads their rows, and counted by each row's share", async () => {
    const kinds = ["1 | Tree | Kind | Crates", "2 | Quince | a | 4", "3 | Medlar | b | 5", "4 | Damson | a | 6"];
    const beside = (range: string): string[] => [...kinds, "E1: a", `F1: =SUMIF(${range})`];
    expect(await leftOut(beside("B3:B4,E1,C3:C4"), typed("5 | Hornbeam | a | 7"))).toEqual([
      "- Sheet1 row 5 is in no total: F1 totals B3:B4 and C3:C4, which end right above it; to count it, make those B3:B5 and C3:C5",
    ]);
    expect(await leftOut(beside("B2:B4,E1,C2:C4"), typed("5 | Hornbeam | a | 7"))).toEqual([]);
    const shares = LIST.map((l, k) => (k === 0 ? `${l} | Share` : `${l} | =B${k + 1}/SUM(B$2:B$4)`));
    expect(await leftOut(shares, typed("A5: Hornbeam", "B5: 7"))).toEqual([]);
  });

  it("are named with a lookup that would not find them", async () => {
    const beside = (range: string): string[] => [...LIST, "D1: Medlar", `E1: =VLOOKUP(D1,${range},2,FALSE)`];
    expect(await leftOut(beside("A3:B4"), typed("A5: Hornbeam", "B5: 7"))).toEqual([
      "- Sheet1 row 5 is left out: E1 reads A3:B4, which ends right above it; to take it in, make that A3:B5",
    ]);
    expect(await leftOut(beside("A2:B4"), typed("A5: Hornbeam", "B5: 7"))).toEqual([]);
  });
});

it.each([
  ["a total of the list", LIST.concat("D1: =MAX(B2:B4)"), ["A5: In all", "B5: =SUM(B2:B4)"]],
  ["a section with its own total", HEADED, ["10 | East wall |  |  | =SUM(D11:D12)", "11 | Hornbeam | 1 | 1 | 2", "12 | Spruce | 1 | 1 | 2"]],
  ["a figure the year's total counts", LIST.concat("D1: =SUM(B2:B4)", "D2: =SUM(B2:B13)"), ["A5: Hornbeam", "B5: 7"]],
  ["a figure the next total counts", LIST.concat("D1: =SUM(B2:B4)", "D3: =SUM(B5:B7)"), ["A5: Hornbeam", "B5: 7"]],
  ["a remark", LIST.concat("D1: =COUNTA(A2:A4)"), ["A5: Counted by hand"]],
  [
    "a row under means of three rows",
    ["1 | Tree | Crates | Mean", "2 | Quince | 4 |", "3 | Medlar | 5 | =AVERAGE(B2:B4)", "4 | Damson | 6 | =AVERAGE(B3:B5)", "5 | Bullace | 7 |"],
    ["6 | Hornbeam | 8 |"],
  ],
])("names no row for %s", async (_what, lines, added) => {
  expect(await leftOut(lines, typed(...added))).toEqual([]);
});
