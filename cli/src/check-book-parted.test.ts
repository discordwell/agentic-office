// ao check names a figure typed over a formula that showed another cell, where that cell still holds the old one.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { isTold } from "@agentic-office/service/ao/check";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BEDS = [["Alder", 12.5], ["Tern", 8], ["Heron", 6]] as const;

/** The beds with their areas, and a sheet of yields that shows each area by a formula, but where `typed` has a cell. */
function orchard(typed: Readonly<Record<number, XCell>> = {}, areas: readonly number[] = BEDS.map(([, n]) => n), formula = (r: number): string => `Beds!B${r}`): string {
  const [beds, yields] = [new XSheet("Beds"), new XSheet("Yields")];
  beds.line(1, 1, [{ v: "Bed" }, { v: "Area" }]);
  yields.line(1, 1, [{ v: "Bed" }, { v: "Area" }, { v: "Crates" }]);
  BEDS.forEach(([v], k) => {
    beds.line(k + 2, 1, [{ v }, { v: areas[k] ?? 0 }]);
    yields.line(k + 2, 1, [{ v }, typed[k + 2] ?? { f: formula(k + 2), v: areas[k] ?? 0 }, { v: 40 + k }]);
  });
  return bookFile("Orchard.xlsx", [beds, yields]);
}
async function said(now: string, old = orchard()): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("typed"));
}

it("names the cell that keeps the old figure, and where the new one goes", async () => {
  expect(await said(orchard({ 2: { v: 11.75 } }))).toEqual([
    '- sheet "Yields", B2: "11.75" is typed over the formula `=Beds!B2`, and Beds!B2 still holds "12.5". Type the new figure in Beds!B2 and put the formula back, or say in your reply that Beds!B2 keeps the old one, and why.',
  ]);
});

it("says only that a number is typed where the cell holds the same one, was changed too, or where the formula reckoned", async () => {
  const typed = [expect.stringContaining("a typed number stands where the formula")];
  expect(await said(orchard({ 2: { v: 12.5 } }))).toEqual(typed);
  expect(await said(orchard({ 2: { v: 11.75 } }, [11.75, 8, 6]))).toEqual(typed);
  const twice = (r: number): string => `Beds!B${r}*2`;
  expect(await said(orchard({ 2: { v: 11.75 } }, undefined, twice), orchard({}, undefined, twice))).toEqual(typed);
});

it("is told by a reply that says what the other sheet keeps", () => {
  const key = "parted from Beds";
  expect(isTold({ key }, "The sheet Beds still has 12.5 for the whole bed.")).toBe(true);
  expect(isTold({ key }, "I left Beds as it was, since the grass strip counts there.")).toBe(true);
  expect(isTold({ key }, "Alder's area is 11.75 now, and its yield went up. The rest is unchanged.")).toBe(false);
});
