// ao check on the foot of a bill: a rate that its label gives and its formula does not take, and a total that adds single
// cells and leaves one of them out now, or takes one twice.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

interface Foot {
  readonly label?: string;
  readonly tax?: string;
  readonly total?: string;
  readonly rate?: number;
  readonly more?: readonly (readonly XCell[])[];
}
/** Sheet "Bills": three lines of a bill, what they come to in D5, the tax on that in D6 and the total in D7. */
function bill({ label = "Tax at 20%", tax = "D5*0.2", total = "D5+D6", rate, more = [] }: Foot = {}): string {
  const s = new XSheet("Bills");
  s.line(1, 1, ["For", "How many", "Each (£)", "In all (£)"].map((v) => ({ v })));
  ([["Berth", 2, 480], ["Winter store", 2, 120], ["Key", 3, 15]] as const).forEach(([v, n, each], k) => s.line(k + 2, 1, [{ v }, { v: n }, { v: each }, { f: `B${k + 2}*C${k + 2}`, v: n * each }]));
  s.line(5, 1, [{ v: "Subtotal" }]);
  s.line(6, 1, [{ v: label }]);
  s.line(7, 1, [{ v: "Total" }]);
  s.put(5, 4, { f: "SUM(D2:D4)", v: 1245 });
  s.put(6, 4, { f: tax, v: 249 });
  s.put(7, 4, { f: total, v: 1494 });
  if (rate !== undefined) s.line(9, 1, [{ v: "Rate of tax" }, { v: rate, s: { numFmt: "0%" } }]);
  more.forEach((cells, k) => s.line(11 + k, 1, cells));
  return bookFile("Bills.xlsx", [s]);
}
async function said(now: Foot, old: Foot = {}): Promise<string[]> {
  const { text } = await runAo(["check", bill(now), "--against", bill(old)], { PATH: "" });
  return text.split("\n").filter((l) => /^- .*(?:says \d|counted before|twice)/u.test(l));
}

it("names a rate in a label that its formula does not take, whichever of the two was changed", async () => {
  expect(await said({ label: "Tax at 5%" })).toEqual(['- sheet "Bills", D6: "Tax at 5%" says 5%, and `=D5*0.2` takes 20%. Put right the one that is wrong.']);
  expect(await said({ tax: "D5*0.05" })).toEqual(['- sheet "Bills", D6: "Tax at 20%" says 20%, and `=D5*0.05` takes 5%. Put right the one that is wrong.']);
  expect(await said({ rate: 0.05, tax: "D5*$B$9" }, { rate: 0.2 })).toEqual(['- sheet "Bills", D6: "Tax at 20%" says 20%, and `=D5*$B$9` takes 5% from B9. Put right the one that is wrong.']);
});

it("says nothing of a rate that the label gives in another way, or of a label that names no rate", async () => {
  expect(await said({ label: "Tax at 5%", tax: "D5*5%" })).toEqual([]);
  expect(await said({ label: "Discount (5%)", tax: "D5*(1-0.05)-D5" })).toEqual([]);
  expect(await said({ label: "With tax, 5%", tax: "D5*1.05" })).toEqual([]);
  expect(await said({ label: "Offer 70% of the price asked", tax: "D5*0.35" })).toEqual([]);
  expect(await said({ label: "Tax at 5%" }, { label: "Tax at 5%" })).toEqual([]);
  expect(await said({ label: "Interest at 9% a year", tax: "D5*0.0075" })).toEqual([]);
  expect(await said({ label: "Interest at 9% a year", tax: "D5*0.05" })).toHaveLength(1);
});

it("says nothing of a percent in the name of an article, whose list is reckoned at one rate", async () => {
  const shop = (names: readonly string[], f?: (row: number) => string): string => {
    const s = new XSheet("Shop");
    s.line(1, 1, ["Article", "Price", ...(f === undefined ? [] : ["With tax"])].map((v) => ({ v })));
    names.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 3 + k }, ...(f === undefined ? [] : [{ f: f(k + 2), v: 3.6 + 1.2 * k }])]));
    return bookFile("Shop.xlsx", [s]);
  };
  const lines = async (...names: readonly string[]): Promise<string[]> => (await runAo(["check", shop(names, (r) => `B${r}*1.2`), "--against", shop(names)], { PATH: "" })).text.split("\n").filter((l) => l.includes("says 5%"));
  expect(await lines("Vinegar 5%", "Rope", "Varnish")).toEqual([]);
  expect(await lines("Tax at 5%", "Tax at 20%")).toHaveLength(1);
});

it("names a total of single cells that leaves one out now, or takes one twice", async () => {
  expect(await said({ total: "D5" })).toEqual(['- sheet "Bills", D7: `=D5` leaves out D6 ("Tax at 20%"), which it counted before. Add it too, or say in your reply why it is not counted.']);
  expect(await said({ total: "D5+D6+D6" })).toEqual(['- sheet "Bills", D7: `=D5+D6+D6` adds D6 ("Tax at 20%") twice. Take it once.']);
  // Another cell that holds both took their place.
  expect(await said({ total: "D11", more: [[{ v: "Both" }, { v: "" }, { v: "" }, { f: "SUM(D5:D6)", v: 1494 }]] })).toEqual([]);
  expect(await said({ total: "D5" }, { total: "D5" })).toEqual([]);
});
