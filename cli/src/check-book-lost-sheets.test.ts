// ao check on formulas that read a sheet by a name that no sheet of the workbook has: a renamed one is named with its new
// name, and one that was taken out, or never was, as a sheet the workbook does not hold.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Hives and their honey on the sheet `hives` calls it, none where null, and a sheet that adds it up from the sheet `from`. */
function book(hives: string | null, from = "Hives", title = "Summary of the year"): string {
  const list = new XSheet(hives ?? "");
  list.line(1, 1, [{ v: "Hive" }, { v: "Honey, kg" }]);
  ["Lime", "Clover", "Heather", "Borage", "Thyme"].forEach((name, k) => list.line(k + 2, 1, [{ v: name }, { v: 12 + k }]));
  const sum = new XSheet("Summary");
  sum.line(1, 1, [{ v: title }]);
  sum.line(2, 1, [{ v: "All honey, kg" }, { v: 70, f: `SUM(${from}!B2:B6)` }]);
  sum.line(3, 1, [{ v: "Best hive, kg" }, { v: 16, f: "MAX(Honey)" }]);
  sum.line(4, 1, [{ v: "Twice that" }, { v: 140, f: "B2*2" }]);
  return written("Hives.xlsx", writeXlsx({ title: "Hives", sheets: hives === null ? [sum] : [list, sum], names: [{ name: "Honey", formula: `${from}!$B$2:$B$6` }], date1904: false }));
}
const said = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

it("names the new name of a sheet for what still reads it by the old one, and nothing that comes of it", async () => {
  expect(await said(book("North hives"), book("Hives"))).toEqual([
    `- Summary!B2 and the name "Honey": they read a sheet "Hives", \`=SUM(Hives!B2:B6)\`, which is named "North hives" now: an error stands in place of the figures. Write the new name in each, \`=SUM('North hives'!B2:B6)\`.`,
  ]);
});

it("says of a sheet that was taken out, or that never was there, that the workbook does not hold it", async () => {
  const gone = (await said(book(null), book("Hives"))).filter((l) => l.includes("Summary!B2"));
  expect(gone).toHaveLength(1);
  expect(gone[0]).toContain('they read a sheet "Hives", `=SUM(Hives!B2:B6)`, that the workbook does not hold: an error stands in place of the figures. Have each read a sheet that holds those figures, or put the sheet back.');
  expect((await said(book("Hives", "Hive"))).join("\n")).toContain('they read a sheet "Hive", `=SUM(Hive!B2:B6)`, that the workbook does not hold');
});

it("says nothing of such a formula that stood in the old workbook too, nor of one that reads another workbook", async () => {
  expect(await said(book("Hives", "Hive", "Summary of all years"), book("Hives", "Hive"))).toEqual([]);
  expect((await said(book("Hives", "[1]Honeys"))).filter((l) => l.includes("does not hold"))).toEqual([]);
});
