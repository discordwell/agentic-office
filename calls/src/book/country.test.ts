// A workbook read and worked out as the Excel of a person's country does it: what a formula reads out of words and
// writes into them, what they type, what they see, and which day it is there.
import { expect, test } from "vitest";
import { change, compare, join, read, type BookChanged, type BookEdit, type BookReading, type ChangeOptions, type ReadOptions } from "../index.ts";
import { book, DAY, GERMAN, LONG, MOMENT, MONEY, type Given } from "../testing/book.ts";

const NOW = new Date("2027-04-09T23:30:00Z");
async function changed(file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions>): Promise<BookChanged> {
  const r = await change(file, edits, { author: "Ann Teal", now: NOW, ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<BookReading> {
  const r = await read(file, options);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
const codes = async (file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions>): Promise<string[]> =>
  (await change(file, edits, { author: "Ann Teal", now: NOW, ...more })).refused.map((r) => r.code);

/** A sheet whose first cell is a number, and under it a formula a row, with no value. */
const asked = (first: Given, ...formulas: readonly string[]): Uint8Array => book([{ name: "Loft", rows: [[first], ...formulas.map((f): Given[] => [{ f }])] }]);
/** What each of those formulas comes to once the first cell holds `value`. */
async function worked(file: Uint8Array, value: number, country?: string): Promise<unknown[]> {
  const r = await changed(file, [{ cell: "Loft!A1", value }], country === undefined ? {} : { country });
  return r.changes.slice(1).map((c) => c.empty?.code ?? c.holds[0]?.value);
}

test("a formula reads and writes words by the habits of the country", async () => {
  const file = asked(1, 'A1+MONTH("03.04.2027")', 'TEXT(A1+46479,"TT.MM.JJJJ")', 'TEXT(A1*1234.5,"#.##0,00")', 'A1*1.5&" kg"', 'A1*VALUE("1.234,50")', 'IF(A1>0,"am "&TEXT(A1+46479,"T. MMMM"),"")', 'LEN(A1*0.25)', '(A1>1)&""');
  expect(await worked(file, 2, "DE")).toEqual([6, "03.04.2027".replace("03", "04"), "2.469,00", "3 kg", 2469, "am 4. April", 3, "WAHR"]);
  expect(await worked(asked(1, 'A1+MONTH("03/04/2027")', 'TEXT(A1+46479,"dd/mm/yyyy")', 'A1*1.25&""'), 1.5, "GB")).toEqual([5.5, "03/04/2027", "1.875"]);
  expect(await worked(asked(1, 'A1+MONTH("03/04/2027")'), 2)).toEqual([5]);
});

test("a number with a fraction goes into a text with the country's sign, and a criterion is read by it", async () => {
  const rows: Given[][] = [["Oar", 1.5, { f: 'B1&" m"', v: "1,5 m" }], ["Mast", 7.25, { f: 'COUNTIF(B1:B2,">1,75")', v: 1 }], ["Keel", 2, { f: 'SUMIF(B1:B3,">"&B3)', v: 7.25 }]];
  const r = await changed(book([{ name: "Loft", rows }]), [{ cell: "Loft!B1", value: 2.5 }], { country: "DE" });
  expect(r.changes.map((c) => [c.cells, c.holds[0]?.value])).toEqual([["B1", 2.5], ["C1", "2,5 m"], ["C2", 2], ["C3", 9.75]]);
});

test("what is not settled for a country is left for Excel, and says so", async () => {
  const file = book([{ name: "Loft", rows: [[1], [{ f: 'TEXT(A1,"[$-407]TTTT")', v: "Sonntag" }], [{ f: "FIXED(A1,1)", v: "1,0" }]] }]);
  const r = await changed(file, [{ cell: "Loft!A1", value: 2 }], { country: "DE" });
  expect(r.changes.slice(1).map((c) => [c.cells, c.empty?.code])).toEqual([["A2", "engine_lacks"], ["A3", "engine_lacks"]]);
  for (const c of r.changes.slice(1)) expect(c.empty?.said).toContain("country");
});

test("what a person typed is what their Excel makes of it", async () => {
  const file = book([{ name: "Loft", rows: [["x"], [{ v: 5, s: MONEY }], [{ v: 46480, s: DAY }]] }]);
  const typed = async (words: string, country?: string): Promise<unknown> =>
    (await changed(file, [{ cell: "Loft!A1", typed: words }], country === undefined ? {} : { country })).changes[0]?.holds[0]?.value;
  expect(await Promise.all(["03.04.2027", "3.4.", "1.234,50", "12,5 %", "wahr", "'007", "Gig 4", "3. April 2027 14:30"].map((w) => typed(w, "DE")))).toEqual([
    { date: "2027-04-03" }, { date: "2027-04-03" }, 1234.5, 0.125, true, "007", "Gig 4", { date: "2027-04-03T14:30" },
  ]);
  expect([await typed("4/3/2027"), await typed("3/4/2027", "GB"), await typed("1,234.50")]).toEqual([{ date: "2027-04-03" }, { date: "2027-04-03" }, 1234.5]);
  expect(await codes(file, [{ cell: "Loft!A1", typed: "=SUMME(A1:A2)" }], { country: "DE" })).toEqual(["typed_formula"]);
});

test("words of the country in a line are read by it, what read gave stays, and what is two things is refused", async () => {
  const file = book([{ name: "Loft", rows: [["Boat", "Day", "Fee"], ["Gig 1", { v: 46480, s: DAY }, 1.5], ["Gig 2", { v: 46481, s: DAY }, 2.5], ["Gig 3", { v: 46482, s: DAY }, 3.5]] }]);
  const row = (await reading(file)).lines.find((l) => l.line === "Loft!2:2")?.text ?? "";
  expect(row).toBe("2 | Gig 1 | 2027-04-03 | 1.5");
  const r = await changed(file, [{ line: "Loft!2:2", text: row.replace("2027-04-03", "09.04.2027") }, { after: "Loft!4:4", text: "+ | Gig 4 | 10.4.2027 | 1.234,75" }], { country: "DE" });
  expect(r.changes.filter((c) => c.part === "cells").map((c) => c.holds.map((h) => h.value))).toEqual([[{ date: "2027-04-09" }], ["Gig 4", { date: "2027-04-10" }, 1234.75]]);
  expect(await codes(file, [{ line: "Loft!2:2", text: row.replace("1.5", "3.5") }], { country: "DE" })).toEqual(["value_ambiguous"]);
});

test("cells are shown as in the country, and their values and lines are the same everywhere", async () => {
  const file = book([{ name: "Loft", rows: [[{ v: 1234.5, s: MONEY }, 0.25, true, { v: 46480, s: DAY }]] }]);
  const [here, there] = [await reading(file), await reading(file, { country: "DE" })];
  expect(there.cells.map((c) => c.shown)).toEqual(["1.234,50", "0,25", "WAHR", "2027-04-03"]);
  expect([there.lines, there.cells.map((c) => c.value)]).toEqual([here.lines, here.cells.map((c) => c.value)]);
});

test("TODAY is the day it is there, in what is read and in what a change works out", async () => {
  const file = book([{ name: "Loft", rows: [[{ f: "TODAY()", v: 46000, s: DAY }, { f: "A1+C1", v: 46001, s: DAY }, 1, { f: 'WEBSERVICE("https://example.com/")&A1', v: "x" }]] }]);
  const days = async (options: ReadOptions): Promise<unknown[]> => (await reading(file, options)).cells.map((c) => c.value);
  expect(await days({})).toEqual([{ date: "2025-12-09" }, { date: "2025-12-10" }, 1, "x"]);
  expect(await days({ now: NOW, timeZone: "UTC" })).toEqual([{ date: "2027-04-09" }, { date: "2027-04-10" }, 1, "x"]);
  expect(await days({ now: NOW, timeZone: "Europe/Berlin" })).toEqual([{ date: "2027-04-10" }, { date: "2027-04-11" }, 1, "x"]);
  const r = await changed(file, [{ cell: "Loft!E1", formula: "=TODAY()+C1" }], { timeZone: "Europe/Berlin" });
  expect(r.changes.find((c) => c.cells === "E1")?.holds[0]?.value).toEqual({ date: "2027-04-11" });
});

test("a country or a time zone that is none is refused, and nothing is done", async () => {
  const file = book([{ name: "Loft", rows: [[1]] }]);
  expect(await codes(file, [{ cell: "Loft!A1", value: 2 }], { country: "Germany" })).toEqual(["country_unknown"]);
  expect((await read(file, { now: NOW, timeZone: "Berlin" })).ok).toBe(false);
});

test("a criterion is read once, wherever it comes from, and a number sought among texts that countries read apart is left for Excel", async () => {
  const ask = async (rows: readonly (readonly Given[])[], formula: string, country?: string): Promise<unknown> => {
    const r = await changed(book([{ name: "Loft", rows }]), [{ cell: "Loft!H1", formula }], country === undefined ? {} : { country });
    const c = r.changes.find((x) => x.cells === "H1");
    return c?.empty?.code ?? c?.holds[0]?.value;
  };
  const two: Given[][] = [[1.5, null, ">=1,5"], [2.5]];
  expect(await Promise.all(["C1", '">=1,5"', '">1,2"&""'].map((c) => ask(two, `=COUNTIF(A1:A2,${c})`, "DE")))).toEqual([2, 2, 2]);
  expect(await ask([[1.234, 1, "1,234"], [1234, 2]], "=SUMIF(A1:A2,C1,B1:B2)", "DE")).toBe(1);
  expect(await Promise.all(["DE", "GB", undefined].map((c) => ask([[0.5], ["50%"]], '=COUNTIF(A1:A2,"50%")', c)))).toEqual([2, 2, 2]);
  expect(await ask([[true], ["WAHR"]], '=COUNTIF(A1:A2,"WAHR")', "DE")).toBe(1);
  expect(await ask([[1.5], ["1.5"], ["1,5"]], '=COUNTIF(A1:A3,"1,5")', "DE")).toBe("engine_lacks");
  expect(await ask([[46478], [46490]], '=COUNTIF(A1:A2,">03.04.2027")')).toBe("engine_lacks");
});

test("a truth value stands in a text as the country writes it, and TEXTJOIN keeps its own", async () => {
  const file = asked(1, 'CONCAT("a",A1>1)', 'TEXTJOIN("-",TRUE,A1>1,"b")', 'TEXTJOIN(A1>1,TRUE,"b","c")');
  expect(await worked(file, 2)).toEqual(["aTRUE", "TRUE-b", "bTRUEc"]);
  expect(await worked(file, 2, "DE")).toEqual(["aWAHR", "WAHR-b", "bWAHRc"]);
});

test("zeros before a number, the country's own spaces and its short months are typed as well, and a line may leave its address out", async () => {
  const file = book([{ name: "Loft", rows: [["x"]] }]);
  const typed = async (edit: BookEdit, country: string): Promise<unknown> => (await changed(file, [edit], { country })).changes[0]?.holds[0]?.value;
  const words: (readonly [string, string, unknown])[] = [["0042", "GB", 42], ["1 234,50", "SE", 1234.5], ["1\u00a0234,50", "FR", 1234.5], ["3. Mrz 2027", "DE", { date: "2027-03-03" }], ["3. Mär 2027", "DE", { date: "2027-03-03" }]];
  for (const [w, country, value] of words) expect(await typed({ cell: "Loft!A1", typed: w }, country)).toEqual(value);
  expect(await typed({ line: "Loft!A1", text: "3.4.2027" }, "DE")).toEqual({ date: "2027-04-03" });
  expect(await codes(file, [{ line: "Loft!A1", text: "1.234" }], { country: "DE" })).toEqual(["value_ambiguous"]);
});

test("a day with its time, one in a language of its own and a long one are shown as that country's Excel does", async () => {
  const at = 46460.5;
  const file = book([{ name: "Loft", rows: [[{ v: at, s: MOMENT }, { v: at, s: GERMAN }, { v: at, s: LONG }]] }]);
  const shown = async (country?: string): Promise<string[]> => (await reading(file, country === undefined ? {} : { country })).cells.map((c) => c.shown);
  expect(await shown()).toEqual(["3/14/2027 12:00", "14. März 2027", "Sunday, March 14, 2027"]);
  expect(await shown("DE")).toEqual(["14.03.2027 12:00", "14. März 2027", "Sonntag, 14. März 2027"]);
  expect(await shown("FR")).toEqual(["14/03/2027 12:00", "14. März 2027", "dimanche 14 mars 2027"]);
});

test("what read cannot work out for the day keeps its value and says why", async () => {
  const { cells } = await reading(book([{ name: "Loft", rows: [[{ f: "TODAY()", v: 46000 }, { f: 'WEBSERVICE("https://example.com/")&A1', v: "x" }]] }]), { now: NOW, timeZone: "UTC" });
  expect(cells.map((c) => [c.value, c.older?.code])).toEqual([[46486, undefined], ["x", "engine_lacks"]]);
});

test("in a line for the United States a day is typed month first, and with no country it is words", async () => {
  const file = book([{ name: "Loft", rows: [["x", 1]] }]);
  const line = [{ line: "Loft!A1", text: "A1: 03/04/2027" }];
  expect((await changed(file, line, { country: "US" })).changes[0]?.holds[0]).toMatchObject({ value: { date: "2027-03-04" } });
  expect((await changed(file, line, {})).changes[0]?.holds[0]).toMatchObject({ value: "03/04/2027" });
});

test("compare and join show cells, and join works formulas out, as the Excel of the country does", async () => {
  const of = (n: number, hours: number): Uint8Array => book([{ name: "Loft", rows: [[{ v: n, s: MONEY }, { v: hours }, { f: '(A1*B1)&" m"', v: `${String(n * hours).replace(".", ",")} m` }]] }]);
  const [base, theirs, now] = [of(1.5, 1), of(2.5, 1), of(1.5, 3)];
  const seen = await compare(base, theirs, { country: "DE" });
  expect(seen.ok && seen.format === "workbook" && seen.changes[0]?.holds[0]?.shown).toBe("2,50");
  const r = await join({ base, theirs, now }, { author: "Ann Teal", country: "DE", date: NOW });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  expect(r.changes.map((c) => c.holds[0]?.value)).toEqual([2.5, "7,5 m"]);
  expect(await compare(base, theirs, { country: "Atlantis" })).toMatchObject({ ok: false, refused: [{ code: "country_unknown" }] });
});
