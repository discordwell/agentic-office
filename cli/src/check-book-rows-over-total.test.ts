// ao check on a sheet with more than one "Total": a total that rows were put in over is still the one of its own list,
// and the new row that stands where it stood is not taken for it.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Cell = string | number;
const book = (rows: readonly (readonly Cell[])[]): string => {
  const s = new XSheet("Quay");
  rows.forEach((r, k) => s.line(k + 1, 1, r.map((v) => ({ v }))));
  return bookFile("Quay.xlsx", [s]);
};
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HEAD = ["Boat", "Kept by", "Loads", "Trips"];
const [SKIFF, GIG, BARGE] = [["Skiff", "Tove Berg", 306, 12], ["Gig", "Per Strand", 8, 3], ["Barge", "Ines Ode", 7, 2]];
const LAID_UP = [["Laid up"], HEAD, ["Punt", "Ann Teal", 0, 0], ["Total", "", 0, 0], ["All boats", "", 321, 17]];

it("takes a total with new rows over it for the one it was, and no new row for the total", async () => {
  const old = book([HEAD, SKIFF, GIG, BARGE, ["Total", "", 321, 17], ...LAID_UP]);
  const put = (total: number): string => book([HEAD, SKIFF, ["Gig", "Per Strand", 11, 3], BARGE, ["Coble", "Karl Wren", 31, 4], ["Dory", "Marta Lind", 21, 5], ["Total", "", total, 26], ...LAID_UP.slice(0, -1), ["All boats", "", total, 26]]);
  expect(await said(put(376), old)).toEqual([]);
  expect(await said(put(370), old)).toEqual([expect.stringMatching(/^- Quay!C7 .*"370" was the sum of the rows from Quay!C2 to Quay!C6 and no longer is: they add up to 376\./u)]);
});
