// ao check on figures that a script wrote into a workbook as text: a sum leaves them out and a sort puts them last, while
// the sheet looks right.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function texts(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("reads as") || l.includes("read as"));
}

const DAY = "dd/mm/yyyy";
/** Sheet "Baling": a field a row with its day, its bales and its price. */
function book(...more: readonly (readonly XCell[])[]): string {
  const s = new XSheet("Baling");
  s.cols.push({ min: 1, max: 4, width: 16 });
  s.line(1, 1, [{ v: "Field" }, { v: "Day" }, { v: "Bales" }, { v: "Price" }]);
  const rows = [0, 1, 2, 3, 4].map((k): readonly XCell[] => [{ v: `Field ${k + 1}` }, { v: 46200 + k, s: { numFmt: DAY } }, { v: 40 + k }, { v: 210.5 + k, s: { numFmt: "#,##0.00" } }]);
  for (const [k, row] of [...rows, ...more].entries()) s.line(k + 2, 1, row);
  return bookFile("Baling.xlsx", [s]);
}
const NEW: readonly XCell[] = [{ v: "Field 6" }, { v: "03/07/2026" }, { v: "46" }, { v: "1,216.00" }];

describe("ao check on figures written as text", () => {
  it("names those of new rows with what leaves them out, by their kind, and the format of their column", async () => {
    const [days, numbers, ...rest] = await texts(book(NEW), book());
    expect(rest).toEqual([]);
    expect(numbers).toBe(
      '- sheet "Baling", C7 to D7: texts that read as numbers, "46": a sum leaves them out, and a sort puts them after every number. Write them as numbers (openpyxl: a number, not a string).',
    );
    expect(days).toBe(
      `- sheet "Baling", B7: a text that reads as a date, "03/07/2026": MIN, MAX and a count by date leave it out, and a sort puts it after every date. Write it as a date (openpyxl: a datetime.date, not a string), in its column's format, \`${DAY}\`. Whether 03/07/2026 has the day or the month first, its source says.`,
    );
    expect(await texts(book(NEW), book(NEW))).toEqual([]);
    expect(await texts(book(NEW))).toHaveLength(2);
  });

  it("says nothing of those that only went to another row with a sort", async () => {
    const timed = (...rows: readonly (readonly [string, string | number])[]): string => {
      const s = new XSheet("Shifts");
      s.cols.push({ min: 1, max: 2, width: 16 });
      s.line(1, 1, [{ v: "Name" }, { v: "Start" }]);
      for (const [k, [name, v]] of rows.entries()) s.line(k + 2, 1, [{ v: name }, { v, s: { numFmt: "hh:mm" } }]);
      return bookFile("Shifts.xlsx", [s]);
    };
    const rows = ["Yew", "Oak", "Ash", "Elm", "Fir", "Bay", "Box", "Fig"].map((name, k) => [name, name === "Ash" ? "16:00" : 0.25 + k / 48] as const);
    expect(await texts(timed(...rows.toSorted(([a], [b]) => a.localeCompare(b))), timed(...rows))).toEqual([]);
    expect(await texts(timed(...rows.map(([name, v]) => [name, name === "Fig" ? "17:00" : v] as const)), timed(...rows))).toEqual([expect.stringContaining('"Shifts", B9: a text that reads as a time, "17:00"')]);
  });

  it("names a whole column that was numbers, and leaves codes, words and cells in the Text format", async () => {
    const all = (as: (n: number) => XCell): string => {
      const s = new XSheet("Baling");
      s.line(1, 1, [{ v: "Field" }, { v: "Bales" }]);
      for (let k = 0; k < 6; k++) s.line(k + 2, 1, [{ v: `Field ${k + 1}` }, as(30 + k)]);
      return bookFile("Baling.xlsx", [s]);
    };
    const [line] = await texts(all((n) => ({ v: String(n) })), all((n) => ({ v: n })));
    expect(line).toContain('sheet "Baling", B2 to B7: texts that read as numbers');
    expect(line).toContain("Write them as numbers again");
    const kept: readonly XCell[] = [{ v: "Field 6" }, { v: "too wet" }, { v: "0046" }, { v: "216.00", s: { numFmt: "@" } }];
    expect(await texts(book(kept), book())).toEqual([]);
  });

  it("takes a number in brackets for a loss where others of its column are below nought, and else for one set apart on purpose", async () => {
    const loss = (...more: XCell[]): string => {
      const s = new XSheet("Baling");
      for (const [k, c] of [{ v: "Gain" }, { v: 40 }, { v: 31 }, { v: 52 }, { v: 47 }, ...more].entries()) s.line(k + 1, 1, [{ v: `Field ${k}` }, c]);
      return bookFile("Baling.xlsx", [s]);
    };
    expect(await texts(loss({ v: "(46)" }), loss())).toEqual([]);
    expect(await texts(loss({ v: "(46)" }), loss({ v: 46 }))).toHaveLength(1);
    expect(await texts(loss({ v: -12 }, { v: "(46)" }), loss({ v: -12 }))).toEqual([expect.stringContaining('B7: a text that reads as a number, "(46)"')]);
  });

  it("names a whole column of a new sheet that a script wrote as texts, and no clauses, codes or counts of a kind it cannot tell", async () => {
    const column = (head: string, ...words: readonly string[]): string => {
      const s = new XSheet("Baling");
      s.line(1, 1, [{ v: "Field" }, { v: head }]);
      for (const [k, v] of words.entries()) s.line(k + 2, 1, [{ v: `Field ${k + 1}` }, { v }]);
      return bookFile("Baling.xlsx", [s]);
    };
    for (const [head, ...words] of [["Hectares", "1.25", "12.5", "3.75", ""], ["Cost", "£1,200", "£85", "£310"], ["Weight", "1,250", "980", "1,105"], ["Bales", "30", "31", "28"], ["Change", "3.5", "1.2", "2.4"]] as const)
      expect(await texts(column(head, ...words)), head).toEqual([expect.stringMatching(/^- sheet "Baling", B2 to B4: texts that read as numbers, .* a sum leaves them out/u)]);
    for (const [head, ...words] of [["Clause", "1.1", "1.2", "2.1"], ["", "1.1", "1.2", "1.3"], ["Lot no.", "30", "31", "28"], ["Released", "1.0", "1.1", "2.0"], ["Hectares", "1.25", "12.5", "too wet"], ["Seen", "30", "31", "28"]] as const)
      expect(await texts(column(head, ...words)), head).toEqual([]);
  });

  it("leaves the version of a file that is a text beside its label, and names a price that is one", async () => {
    const cover = (label: string, v: string | number): string => {
      const s = new XSheet("Cover");
      s.line(1, 1, [{ v: "The baling book" }]);
      s.line(3, 1, [{ v: label }, { v }]);
      return bookFile("Baling.xlsx", [s]);
    };
    expect(await texts(cover("Version:", "2.0"), cover("Version:", 1.5))).toEqual([]);
    expect(await texts(cover("Price of a bale", "2.0"), cover("Price of a bale", 1.5))).toEqual([expect.stringContaining('B3: a text that reads as a number, "2.0"')]);
  });

  it("leaves the number of an order, a customer or an account under a list, and names an amount there that is a text", async () => {
    const order = (...more: readonly (readonly [label: string, v: string])[]): string => {
      const s = new XSheet("Order");
      s.line(1, 1, [{ v: "Item" }, { v: "Amount" }]);
      for (const [k, [v, n]] of ([["Rope", 420], ["Paint", 310.5], ["Oars", 45], ["Freight", 80]] as const).entries()) s.line(k + 2, 1, [{ v }, { v: n, s: { numFmt: "#,##0.00" } }]);
      for (const [k, [label, v]] of more.entries()) s.line(k + 6, 1, [{ v: label }, { v }]);
      return bookFile("Order.xlsx", [s]);
    };
    for (const row of [["Our order no.", "45001287"], ["Customer number:", "80412"], ["Account to pay to", "15034012345"], ["Phone", "55512345"]] as const) expect(await texts(order(row), order()), row[0]).toEqual([]);
    for (const row of [["Number of coats", "12"], ["Shed no. 4", "120"], ["Phone", "45"], ["No deposit", "300"]] as const)
      expect(await texts(order(row), order()), row[0]).toEqual([expect.stringContaining(`"Order", B6: a text that reads as a number, "${row[1]}"`)]);
  });

  it("leaves a new column of hours, of shelves or of cost centres, and names one of prices", async () => {
    const courses = (head: string | null, ...words: readonly string[]): string => {
      const s = new XSheet("Courses");
      s.line(1, 1, [{ v: "Course" }, { v: "Seats" }, ...(head === null ? [] : [{ v: head }])]);
      for (const [k, v] of ["Knots", "Glazes", "Oars"].entries()) s.line(k + 2, 1, [{ v }, { v: 12 + k }, ...(head === null ? [] : [{ v: words[k] ?? "" }])]);
      return bookFile("Courses.xlsx", [s]);
    };
    for (const [head, ...words] of [["Starts", "18.30", "19.00", "10.15"], ["Shelf", "641.50", "797.10", "616.02"], ["Cost centre", "4100", "4120", "4100"]] as const) expect(await texts(courses(head, ...words), courses(null)), head).toEqual([]);
    for (const [head, ...words] of [["Price", "18.30", "19.00", "10.15"], ["Hectares", "18.31", "19.00", "10.15"], ["Cost", "4100", "4120", "4100"]] as const)
      expect(await texts(courses(head, ...words), courses(null)), head).toEqual([expect.stringContaining('"Courses", C2 to C4: texts that read as numbers')]);
  });

  it("leaves the numbers of lines and of versions that were made texts, 1.2 beside 1.10", async () => {
    const list = (head: string, as: (n: number) => XCell, ...others: readonly string[]): string => {
      const s = new XSheet("Baling");
      s.line(1, 1, [{ v: head }, { v: "Step" }]);
      for (const [k, n] of [1.2, 1.3, 1.4, 1.9].entries()) s.line(k + 2, 1, [as(n), { v: `Turn the ${k + 2} rows` }]);
      for (const [k, v] of others.entries()) s.line(k + 6, 1, [{ v }, { v: `Tie the ${k + 6} bales` }]);
      return bookFile("Baling.xlsx", [s]);
    };
    const made = async (head: string, ...others: readonly string[]): Promise<string[]> => texts(list(head, (n) => ({ v: String(n) }), ...others), list(head, (n) => ({ v: n }), ...others));
    expect(await made("Rank", "1.10")).toEqual([]);
    expect(await made("Rank", "0.9.3")).toEqual([]);
    expect(await made("Version")).toEqual([]);
    expect(await made("Hours", "too wet")).toEqual([expect.stringContaining("A2 to A5: texts that read as numbers")]);
  });

  it("names the texts that a total of a new sheet leaves out, however few figures stand by them", async () => {
    const costs = (as: (n: number) => XCell): string => {
      const s = new XSheet("Costs");
      s.line(1, 1, [{ v: "Item" }, { v: "Cost" }]);
      s.line(2, 1, [{ v: "Twine" }, as(1200.5)]);
      s.line(3, 1, [{ v: "Diesel" }, { v: 9100 }]);
      s.line(4, 1, [{ v: "Total" }, { f: "SUM(B2:B3)", v: 9100 }]);
      const first = new XSheet("Baling");
      first.line(1, 1, [{ v: "Field" }, { v: "Bales" }]);
      return bookFile("Baling.xlsx", [first, s]);
    };
    const [line, ...rest] = await texts(costs(() => ({ v: "£1,200.50" })), book());
    expect(rest).toEqual([]);
    expect(line).toContain('sheet "Costs", B2: a text that reads as a number, "£1,200.50": a sum leaves it out');
    expect(await texts(costs((v) => ({ v })), book())).toEqual([]);
  });
});
