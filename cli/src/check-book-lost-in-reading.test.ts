// ao check on what a script loses as it reads a list, or an old sheet, into a workbook: the zeros a code begins with,
// the day and the month in each other's place, the answers "None" and "NA", the point that parts thousands, and whole
// numbers that are "101.0".
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const DAY = { numFmt: "dd/mm/yyyy" };
type Value = string | number | null | { readonly day: number };
/** Sheet "Moorings" of these columns, each a heading and its values. */
function book(columns: Readonly<Record<string, readonly Value[]>>, name = "Moorings.xlsx", width = 24): string {
  const s = new XSheet("Moorings");
  const heads = Object.keys(columns);
  s.cols.push({ min: 1, max: heads.length, width });
  s.line(1, 1, heads.map((v) => ({ v, s: { font: { bold: true } } })));
  Object.values(columns).forEach((values, k) =>
    values.forEach((v, r) => {
      if (v !== null) s.put(r + 2, k + 1, typeof v === "object" ? { v: v.day, s: DAY } : { v });
    }),
  );
  return bookFile(name, [s]);
}
/** The same columns as a list beside the workbook at `file`, which is given back. */
function beside(file: string, columns: Readonly<Record<string, readonly string[]>>, separator = ","): string {
  const heads = Object.keys(columns);
  const rows = (columns[heads[0] ?? ""] ?? []).map((_, r) => heads.map((h) => columns[h]?.[r] ?? ""));
  writeFileSync(join(dirname(file), "boats.csv"), [heads, ...rows].map((r) => r.join(separator)).join("\r\n"));
  return file;
}
async function findings(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const BOATS = ["Heron", "Teal", "Wigeon", "Pochard", "Smew"];

describe("ao check on codes that lost their zeros", () => {
  const codes = ["00412", "00087", "01930", "10422", "20011"];
  const numbers = codes.map(Number);

  it("names them where the list beside the workbook writes them, or the workbook as it was", async () => {
    const line = (first: string): string => `- sheet "Moorings", B2 to B4: 3 values under "Berth no" lost the zeros they begin with: ${first}. Read what stands under such a heading as text and write it as text (pandas: dtype=str), unless numbers were asked for.`;
    expect(await findings(beside(book({ Boat: BOATS, "Berth no": numbers }), { boat: BOATS, berth_no: codes }))).toEqual([line('"00412" in boats.csv is 412 here')]);
    expect(await findings(book({ Boat: BOATS, "Berth no": numbers }), book({ Boat: BOATS, "Berth no": codes }))).toEqual([line('"00412" is 412 now')]);
  });

  it("names one code alone that is long enough to be known by itself", async () => {
    const [zips, read] = [["10422", "20011", "04001", "30305", "60612"], [10422, 20011, 4001, 30305, 60612]];
    expect(await findings(book({ Boat: BOATS, Postcode: read }), book({ Boat: BOATS, Postcode: zips }))).toEqual([expect.stringContaining('B4: a value under "Postcode" lost the zeros it begins with: "04001" is 4001 now.')]);
  });

  it("asks for text alone where the numbers left are long as well", async () => {
    const phones = ["07700900413", "07700900857", "07700900120", "07700900366", "07700900901"];
    const now = book({ Boat: BOATS, Phone: phones.map(Number) }, "Moorings.xlsx", 9);
    expect(await findings(beside(now, { Boat: BOATS, Phone: phones }))).toEqual([expect.stringContaining('5 values under "Phone" lost the zeros they begin with: "07700900413" in boats.csv is 7700900413 here.')]);
  });

  it("says nothing of codes that kept them, of amounts, or where the workbook wrote numbers before", async () => {
    expect(await findings(beside(book({ Boat: BOATS, "Berth no": codes }), { Boat: BOATS, "Berth no": codes }))).toEqual([]);
    expect(await findings(beside(book({ Boat: BOATS, Quantity: numbers }), { Boat: BOATS, Quantity: codes }))).toEqual([]);
    const given = beside(book({ Boat: BOATS.slice(0, 3), "Berth no": numbers.slice(0, 3) }), { Boat: BOATS, "Berth no": codes });
    expect(await findings(given, book({ Boat: BOATS.slice(0, 2), "Berth no": numbers.slice(0, 2) }))).toEqual([]);
    // A sheet whose codes have four digits takes another's in its own form.
    const short = [6410, 6430, 6440, 6455, 6420];
    expect(await findings(book({ Boat: BOATS, Berth: short }), book({ Boat: BOATS, Berth: [6410, 6430, 6440, 6455, "06420"] }))).toEqual([]);
  });
});

describe("ao check on days read the other way round", () => {
  /** 4 December, 1 July, 28 May, 9 February and 30 March 2026. */
  const [written, right, turned] = [["04/12/2026", "01/07/2026", "28/05/2026", "09/02/2026", "30/03/2026"], [46360, 46204, 46170, 46062, 46111], [46124, 46029, 46170, 46267, 46111]];
  const days = (ns: readonly number[]): Value[] => ns.map((day) => ({ day }));

  it("names them where a day of the list tells which comes first", async () => {
    expect(await findings(beside(book({ Boat: BOATS, Paid: days(turned) }), { Boat: BOATS, Paid: written }))).toEqual([
      '- sheet "Moorings", B2 to B3 and B5: 3 days under "Paid" have their day and their month in each other\'s place: "04/12/2026" in boats.csv is 2026-04-12 here. Read them with the day first (pandas: dayfirst=True, or format="%d/%m/%Y").',
    ]);
    expect(await findings(book({ Boat: BOATS, Paid: days(turned) }), book({ Boat: BOATS, Paid: days(right) }))).toEqual([
      '- sheet "Moorings", B2 to B3 and B5: 3 days under "Paid" have their day and their month in each other\'s place: "2026-12-04" is 2026-04-12 now. Write the days as they were.',
    ]);
  });

  it("says nothing of days put right, which all fall on one weekday now", async () => {
    /** Thursdays from January to May 2026, and the same with day and month in each other's place. */
    const [thursdays, wrong] = [[46030, 46058, 46086, 46114, 46149], [46235, 46144, 46145, 46057, 46208]];
    expect(await findings(book({ Boat: BOATS, Meeting: days(thursdays) }), book({ Boat: BOATS, Meeting: days(wrong) }))).toEqual([]);
    expect(await findings(book({ Boat: BOATS, Meeting: days(wrong) }), book({ Boat: BOATS, Meeting: days(thursdays) }))).toEqual([expect.stringContaining("have their day and their month in each other's place")]);
  });

  it("says nothing of days read rightly, of others, or where no day tells the order", async () => {
    expect(await findings(beside(book({ Boat: BOATS, Paid: days(right) }), { Boat: BOATS, Paid: written }))).toEqual([]);
    // A new list of days, some of which happen to be another's turned round.
    expect(await findings(beside(book({ Boat: BOATS, Paid: days([46124, 46029, 46201, 46202, 46203]) }), { Boat: BOATS, Paid: written }))).toEqual([]);
    const open = ["04/12/2026", "01/07/2026", "05/08/2026", "09/02/2026", "03/03/2026"];
    expect(await findings(beside(book({ Boat: BOATS, Paid: days([46124, 46029, 46150, 46267, 46084]) }), { Boat: BOATS, Paid: open }))).toEqual([]);
  });
});

describe("ao check on answers that came to be empty", () => {
  const [ill, land] = [["None", "Rot", "None", "", "N/A"], ["NA", "DE", "FR", "NA", "GB"]];

  it("names them where every word that pandas takes for no value is gone", async () => {
    const now = { Boat: BOATS, Faults: [null, "Rot", null, null, null], Flag: [null, "DE", "FR", null, "GB"] };
    expect(await findings(beside(book(now), { Boat: BOATS, Faults: ill, Flag: land }))).toEqual([
      '- sheet "Moorings", B2 to C2, B4 and C5: 4 answers under "Faults" and "Flag" are empty cells: boats.csv says "None" and "NA", which pandas reads as no value at all. Write the words back (pandas keeps them where a file is read with keep_default_na=False), unless empty cells were asked for.',
    ]);
    expect(await findings(book(now), book({ Boat: BOATS, Faults: ill.map((v) => (v === "" ? null : v)), Flag: land }))).toEqual([expect.stringContaining('4 answers under "Faults" and "Flag" are empty cells: they said "None" and "NA", which')]);
  });

  it("says nothing where they stand, or where others are left empty too", async () => {
    expect(await findings(beside(book({ Boat: BOATS, Flag: land }), { Boat: BOATS, Flag: land }))).toEqual([]);
    expect(await findings(beside(book({ Boat: BOATS, Flag: [null, "DE", null, null, "GB"] }), { Boat: BOATS, Flag: land }))).toEqual([]);
  });
});

it("names numbers that are a thousandth of what a list with points in its thousands writes", async () => {
  const list = { Boat: BOATS, Weight: ["1.234", "950", "12.500", "2.075", "870"], Fee: ["1.234,50", "9,95", "12,00", "8,10", "7,00"] };
  const fee = [1234.5, 9.95, 12, 8.1, 7];
  expect(await findings(beside(book({ Boat: BOATS, Weight: [1.234, 950, 12.5, 2.075, 870], Fee: fee }), list, ";"))).toEqual([
    '- sheet "Moorings", B2 and B4 to B5: 3 numbers under "Weight" are a thousandth of what they were: "1.234" in boats.csv is 1.234 here, where the point parts the thousands. Read them so (pandas: thousands=".", decimal=",").',
  ]);
  expect(await findings(beside(book({ Boat: BOATS, Weight: [1234, 950, 12500, 2075, 870], Fee: fee }), list, ";"))).toEqual([]);
});

it("names whole numbers that are texts with a .0, once, and not where a value was written with a point", async () => {
  const [now, was] = [["101.0", "87.0", null, "412.0", "101.0"], ["101", "0087", "", "412", "101"]];
  const line = '- sheet "Moorings", B2 to B3 and B5 to B6: 4 texts under "Berth no" end in ".0", which nobody wrote: "101" in boats.csv is "101.0" here. Write them without it (pandas reads whole numbers so where the column has an empty cell, but not with dtype=str).';
  expect(await findings(beside(book({ Boat: BOATS, "Berth no": now }), { Boat: BOATS, "Berth no": was }))).toEqual([line]);
  expect(await findings(beside(book({ Boat: BOATS, Length: now }), { Boat: BOATS, Length: was }))).toEqual([expect.stringContaining("texts that read as numbers")]);
  expect(await findings(beside(book({ Boat: BOATS, "Berth no": now }), { Boat: BOATS, "Berth no": ["101", "87", "2.5", "412", "101"] }))).toEqual([]);
});

it("holds every model's turn for what nobody can have meant", () => {
  const sure = (key: string): boolean => isSure({ key: `${key} Moorings/Berth no`, rank: 1 });
  expect(["lost zeros", "days turned", "thousandths", "tails"].every(sure)).toBe(true);
  expect(sure("answers emptied")).toBe(false);
});
