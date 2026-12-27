// ao check on amounts that show another currency than their heading says.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOATS = ["Skiff", "Gig", "Barge", "Punt"];
/** Sheet "Bills": a boat a row with what it cost, under `first` in the form `form`, and where `more` is given a second column of amounts. */
function bills(first: string, form: string, more: readonly [heading: string, form: string] | null = null): string {
  const s = new XSheet("Bills");
  s.cols.push({ min: 1, max: 3, width: 18 });
  const bold = { font: { bold: true } } as const;
  s.line(1, 1, ["Boat", first, ...(more === null ? [] : [more[0]])].map((v) => ({ v, s: bold })));
  BOATS.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 120 + k * 35, s: { numFmt: form } }, ...(more === null ? [] : [{ f: `B${k + 2}*2`, v: 240 + k * 70, s: { numFmt: more[1] } }])]));
  return bookFile("Bills.xlsx", [s]);
}
async function said(now: string, old: string | null = null): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === null ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("under \""));
}

it("names amounts that show dollars under a heading in pounds", async () => {
  expect(await said(bills("Cost (£)", "$#,##0"))).toEqual(['- sheet "Bills", B2 to B5: under "Cost (£)" they show $, as in "$120". Put the heading\'s £ in the number format.']);
  expect(await said(bills("Cost in EUR", "[$£-809]#,##0.00"))).toEqual(['- sheet "Bills", B2 to B5: under "Cost in EUR" they show £, as in "£120.00". Put the heading\'s € in the number format.']);
});

it("names a new column alone, and says that the file's own cells had it before", async () => {
  expect(await said(bills("Cost (£)", "$#,##0", ["Twice (£)", "$#,##0"]), bills("Cost (£)", "$#,##0"))).toEqual([
    '- sheet "Bills", C2 to C5: under "Twice (£)" they show $, as in "$240", and so do B2 to B5, which the file had before. Put the heading\'s £ in the number format, and say in your reply that the file\'s own cells show the other sign.',
  ]);
});

it("names a heading put into another currency over cells left as they were", async () => {
  expect(await said(bills("Cost (€)", "£#,##0"), bills("Cost (£)", "£#,##0"))).toEqual(['- sheet "Bills", B2 to B5: under "Cost (€)" they show £, as in "£120". Put the heading\'s € in the number format.']);
});

it("says nothing where the file had it so, where the signs agree, where a heading names two or none, and of a form that follows the reader's own country", async () => {
  expect(await said(bills("Cost (£)", "$#,##0"), bills("Cost (£)", "$#,##0"))).toEqual([]);
  for (const [heading, form] of [["Cost (£)", "£#,##0"], ["Cost (£)", "[$£-809]#,##0"], ["Cost (£)", "[$-409]#,##0"], ["Cost, £ into $", "$#,##0"], ["Cost", "$#,##0"], ["Cost (GBP)", "#,##0"]] as const)
    expect(await said(bills(heading, form)), `${heading} ${form}`).toEqual([]);
  const own = bills("Cost (£)", "$#,##0");
  writeFileSync(own, editedPart(new Uint8Array(readFileSync(own)), "xl/styles.xml", (text) => text.replace(/<numFmts.*<\/numFmts>/su, "").replace(/numFmtId="16\d"/gu, 'numFmtId="5"')));
  expect(await said(own)).toEqual([]);
});

it("says nothing of a total whose own row names the other currency, and names one whose row does not", async () => {
  const withTotal = (label: string | null): string => {
    const s = new XSheet("Bills");
    s.line(1, 1, [{ v: "Boat" }, { v: "Cost (£)" }]);
    BOATS.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 120 + k * 35, s: { numFmt: "£#,##0" } }]));
    if (label !== null) s.line(6, 1, [{ v: label }, { f: "SUM(B2:B5)*1.27", v: 876.3, s: { numFmt: "[$$-409]#,##0.00" } }]);
    return bookFile("Bills.xlsx", [s]);
  };
  for (const label of ["In US dollars, at 1.27", "Total (USD)", "Total in $"]) expect(await said(withTotal(label), withTotal(null)), label).toEqual([]);
  expect(await said(withTotal("Total"), withTotal(null))).toEqual(['- sheet "Bills", B6: under "Cost (£)" it shows $, as in "$876.30". Put the heading\'s £ in the number format.']);
});
