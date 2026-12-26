// ao check on lookups that give another row or column than they did, though they are written as they were: the nearest
// value in a list out of order, a table's column by a typed number, and a sheet named in words.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /looks? for|in words/u.test(l));
}

type Row = readonly (string | number)[];
function sheetOf(name: string, heads: readonly string[], rows: readonly Row[], formula?: (row: number) => string): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, heads.map((v) => ({ v })));
  rows.forEach((r, k) => s.line(k + 2, 1, [...r.map((v) => ({ v })), ...(formula === undefined ? [] : [{ f: formula(k + 2), v: 1 }])]));
  return s;
}
const PARCELS: readonly Row[] = [["P-1", 3], ["P-2", 12], ["P-3", 27]];
const STEPS: readonly Row[] = [[0, 4.5], [10, 7.2], [25, 11]];
const rates = (steps: readonly Row[], how = ",2"): string =>
  bookFile("Parcels.xlsx", [sheetOf("Parcels", ["Parcel", "Weight", "Rate"], PARCELS, (r) => `VLOOKUP(B${r},Rates!$A$2:$B$${steps.length + 1}${how})`), sheetOf("Rates", ["From kg", "Rate"], steps)], []);

it("names lookups for the nearest value in a list that is in order no more", async () => {
  expect(await said(rates([...STEPS, [5, 5.6]]), rates(STEPS))).toEqual([
    '- sheet "Parcels", C2 to C4: they look for the nearest value in Rates!A2:A5, and Excel finds that only in a list in rising order: A5 holds 5 after 25 in A4. Put that list in rising order, each row as a whole, or have the VLOOKUP ask for the value itself (FALSE as its last argument) where that is meant.',
  ]);
  expect(await said(rates([...STEPS, [40, 15]]), rates(STEPS))).toEqual([]);
  expect(await said(rates([...STEPS, [5, 5.6]], ",2,FALSE"), rates(STEPS, ",2,FALSE"))).toEqual([]);
  const mixed = [...STEPS].toReversed();
  expect(await said(rates([...mixed, [5, 5.6]]), rates(mixed))).toEqual([]);
});

it("does not take a lookup for the last value of a list for one that needs it in order", async () => {
  const book = (days: readonly Row[]): string => {
    const s = sheetOf("Tank", ["Day", "Level"], days);
    s.line(1, 4, [{ v: "Last level" }, { f: "LOOKUP(9.99E+307,B:B)", v: 1 }]);
    return bookFile("Tank.xlsx", [s], []);
  };
  expect(await said(book([[46101, 40], [46102, 55], [46103, 31]]), book([[46101, 40], [46102, 55]]))).toEqual([]);
});

const ITEMS: readonly (readonly [string, string, string, number])[] = [["Rope", "Yard", "Larkin", 4.5], ["Paint", "Shop", "Oddie", 11], ["Cleats", "Yard", "Larkin", 21.75]];
const ORDERS: readonly Row[] = [["A-1", "Rope"], ["A-2", "Cleats"]];
function prices(maker: boolean, column: number): string {
  const rows = ITEMS.map(([item, place, by, price]): Row => (maker ? [item, place, by, price] : [item, place, price]));
  const orders = sheetOf("Orders", ["Order", "Item", "Price"], ORDERS, (r) => `VLOOKUP(B${r},Items!$A$2:$${maker ? "D" : "C"}$4,${column},FALSE)`);
  return bookFile("Orders.xlsx", [orders, sheetOf("Items", ["Item", "Place", ...(maker ? ["Maker"] : []), "Price"], rows)], []);
}

it("names lookups that ask for a table's column by a number that is another column's since one was put in", async () => {
  expect(await said(prices(true, 3), prices(false, 3))).toEqual([
    '- sheet "Orders", C2 to C3: they look for column 3 of Items!A2:D4, which was "Price" and is "Maker" now: the columns moved, and the typed number stayed. Ask for column 4, "Price".',
  ]);
  expect(await said(prices(true, 4), prices(false, 3))).toEqual([]);
});

function year(second: string, months: readonly string[] = ["Oct", "Nov", "Dec"]): string {
  const s = sheetOf("Year", ["Month", "Total"], months.map((m) => [m]), (r) => `IFERROR(INDIRECT("'"&A${r}&"'!B2"),"")`);
  s.line(7, 1, [{ f: `HYPERLINK("#'Nov'!A1","November")`, v: "November" }]);
  return bookFile("Year.xlsx", [s, sheetOf("Oct", ["Item", "Cost"], [["Rope", 12]]), sheetOf(second, ["Item", "Cost"], [["Paint", 30]])], []);
}

it("names formulas that name a renamed sheet in words, and none for a sheet that is still to come", async () => {
  expect(await said(year("November"), year("Nov"))).toEqual([
    '- sheet "Year", B3: its formula names the sheet "Nov" in words, and that sheet is called "November" now: the INDIRECT comes to #REF!. Write "November" in sheet "Year", A3, where the formula takes the name from, or leave the sheet its old name.',
    '- sheet "Year", A7: its formula names the sheet "Nov" in words, and that sheet is called "November" now: its link leads nowhere. Write November in it.',
  ]);
  expect(await said(year("Nov"), year("Nov"))).toEqual([]);
});
