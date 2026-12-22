// A list whose one column mixes names and numbers, a perch by its name or its number, is laid out a row a line under its
// own header row, as a list of numbers alone is; and no row among a list's rows is taken for a header, nor the first row
// under a header set apart by its look.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD: XStyle = { font: { bold: true }, fill: "D9E1F2" };
const PERCHES = ["Withy Bank", "Kiln End", "Pond Gate"];

/** The headings of the blocks a sheet of `lines` from row 1 is laid out in, `head` the look of its first row. */
async function blocks(lines: readonly (readonly (string | number)[])[], head?: XStyle): Promise<string[]> {
  const s = new XSheet("Perches");
  lines.forEach((line, k) =>
    s.line(k + 1, 1, line.map((v) => (v === "" ? null : { v, ...(k === 0 && head !== undefined ? { s: head } : {}) }))),
  );
  const file = bookFile("Perches.xlsx", [s]);
  expect((await runAo(["open", file], { PATH: "" })).exit).toBe(0);
  const text = readFileSync(join(`${file}.ao`, "sheets", "Perches.md"), "utf8");
  return text.split("\n").filter((l) => l.startsWith("## "));
}

/** The perch of the k-th bird: a name in every other row of the first twenty, else a number. */
const perch = (k: number): string | number => (k % 2 === 0 && k < 20 ? (PERCHES[k % 3] ?? "") : 3 * k);
const birds = Array.from({ length: 28 }, (_, k) => k);

describe("a list with one column of names and numbers", () => {
  it("is laid out a row a line under its own header row", async () => {
    const rows = birds.map((k) => [`T${201 + k}`, `Bird ${k + 1}`, perch(k), `Ring ${(k % 9) + 1}`, 14 + (k % 5)]);
    expect(await blocks([["Tag", "Bird", "Perch", "Ring", "Weight"], ...rows])).toEqual([
      "## A1:E29: a row a line, its cells in columns A to E · header row 1",
    ]);
  });

  it("is so with two columns more where its header row is bold and filled", async () => {
    const rows = birds.map((k) => [`Bird ${k + 1}`, perch(k), `Ring ${(k % 9) + 1}`]);
    expect(await blocks([["Bird", "Perch", "Ring"], ...rows], HEAD)).toEqual([
      "## A1:C29: a row a line, its cells in columns A to C · header row 1",
    ]);
  });

  it("has none of its rows taken for a header where its own header row looks like any other", async () => {
    const rows = birds.map((k) => [`Bird ${k + 1}`, perch(k), `Ring ${(k % 9) + 1}`]);
    const headed = (await blocks([["Bird", "Perch", "Ring"], ...rows])).map((l) => /header row (\d+)/u.exec(l)?.[1]);
    expect(headed.filter((row) => row !== "1")).toEqual([]);
  });
});

it("a header row set apart by its look heads the row of words right under it, with figures of a form further down", async () => {
  const table = [
    ["Limit", "Rule", "Allowed", "Counted", "Within"],
    ["Perches", "2(a)", "at most nine"],
    ["Birds", "2(b)", "at most forty"],
    ["Visits", "2(c)", "two a day"],
  ];
  const figures = [["Birds ringed", 31, "from the book", 31], ["Birds flown", 4, "from the book", 4]];
  expect(await blocks([...table, [""], ["The counts are worked out from these figures:"], ...figures], HEAD)).toEqual([
    "## A1:E4: a row a line, its cells in columns A to E · header row 1",
  ]);
});

it("a row whose cost is typed as text, the third under its month, is one of the list's rows and heads nothing", async () => {
  const month = (name: string, costs: readonly (string | number)[]): (string | number)[][] => [
    [name.toUpperCase()],
    ...costs.map((cost, k) => [`${name} ${k + 3}`, `Bird ${(k % 4) + 1}`, PERCHES[k % 3] ?? "", cost, "Ring 4"]),
    ["", `${name} total`, "", costs.reduce<number>((sum, c) => sum + (typeof c === "number" ? c : 0), 0)],
    [""],
  ];
  const months = [...month("Jan", [12, 14, 9, 11, 13]), [""], ...month("Oct", [12, 14, "€9.40", 11, 13, 16, 12, 15]), ...month("Nov", [10, 14, 9, 11])];
  expect(await blocks([["Day", "Bird", "Perch", "Cost", "Ring"], ...months], HEAD)).toEqual([
    "## A1:E27: a row a line, its cells in columns A to E · header row 1",
  ]);
});
