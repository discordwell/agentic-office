// ao check on a sheet of months that moves on by one: the last month's formula stands where it stood, and the month
// before it holds a typed number as all before the last do. That is no formula typed over, and one typed over is.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TAKEN: XCell = { f: "C10+C11" };

/** Six months, the names in row 1 and what the stall took in row 3; what the last one adds up stands below. */
function stall(months: readonly string[], taken: readonly XCell[]): string {
  const s = new XSheet("Stall");
  s.line(1, 1, [{ v: "Month" }, ...months.map((v) => ({ v }))]);
  s.line(2, 1, [{ v: "Weather" }, ...months.map((m) => ({ v: `As in ${m}` }))]);
  s.line(3, 1, [{ v: "Taken" }, ...taken]);
  s.line(10, 1, [{ v: "Honey" }, null, { v: 41 }]);
  s.line(11, 1, [{ v: "Wax" }, null, { v: 17 }]);
  return written("Stall.xlsx", writeXlsx({ title: "Stall", sheets: [s], names: [], date1904: false }));
}

const typed = (...n: readonly number[]): XCell[] => n.map((v) => ({ v }));
const OLD = (): string => stall(["January", "February", "March", "April", "May"], [...typed(31, 44, 52, 38), TAKEN]);

async function said(now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", OLD()], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("typed number"));
}

it("says nothing of the month before the last, typed as those before it, where the last one's formula stands on", async () => {
  expect(await said(stall(["February", "March", "April", "May", "June"], [...typed(44, 52, 38, 61), TAKEN]))).toEqual([]);
});

it("says nothing of it where a new month after it takes over its formula, and names it where that one has another or stood there before", async () => {
  const six = ["January", "February", "March", "April", "May", "June"];
  expect(await said(stall(six, [...typed(31, 44, 52, 38, 58), TAKEN]))).toEqual([]);
  expect(await said(stall(six, [...typed(31, 44, 52, 38, 58), { f: "C10*2" }]))).toEqual([expect.stringContaining('sheet "Stall", F3: a typed number stands where the formula `=C10+C11` was')]);
  const { text } = await runAo(["check", stall(six, [...typed(31, 44, 52), { f: "C10" }, { v: 58 }, TAKEN]), "--against", stall(six, [...typed(31, 44, 52), { f: "C10" }, TAKEN, TAKEN])], { PATH: "" });
  expect(text).toContain('sheet "Stall", F3: a typed number stands where the formula `=C10+C11` was');
});

it("says nothing of a typed column put in where the sums stood, which stand on beside it, and names them typed over", async () => {
  const bill = (heads: readonly string[], cells: (row: number) => readonly XCell[]): string => {
    const s = new XSheet("Bill");
    s.line(1, 1, ["What", "Days", "Rate", ...heads].map((v) => ({ v })));
    ["Skiff", "Gig", "Punt", "Loft", "Mooring"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k + 2 }, { v: 15 * (k + 1) }, ...cells(k + 2)]));
    return written("Bill.xlsx", writeXlsx({ title: "Bill", sheets: [s], names: [], date1904: false }));
  };
  const sum = (row: number): XCell => ({ f: `B${row}*C${row}` });
  const old = bill(["Sum"], (r) => [sum(r)]);
  const found = async (now: string): Promise<string[]> => (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.includes("typed number"));
  expect(await found(bill(["Tax rate", "Sum with tax"], (r) => [{ v: 0.2 }, { f: `B${r}*C${r}*(1+D${r})` }]))).toEqual([]);
  expect(await found(bill(["Sum agreed", "Tax"], (r) => [{ v: 30 * r }, { f: `D${r}*0.2` }]))).toEqual([expect.stringContaining("5 typed numbers stand where formulas like `=B2*C2` were")]);
});

it("names the last month's formula typed over, moved on or not", async () => {
  expect(await said(stall(["January", "February", "March", "April", "May"], typed(31, 44, 52, 38, 58)))).toEqual([expect.stringContaining('sheet "Stall", F3: a typed number stands where the formula `=C10+C11` was')]);
  expect(await said(stall(["February", "March", "April", "May", "June"], typed(44, 52, 38, 61, 58)))).toEqual([expect.stringContaining("a typed number stands where the formula `=C10+C11` was")]);
});
