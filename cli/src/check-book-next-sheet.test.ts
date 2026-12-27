// ao check on a month's sheet that a script made from the last one: the title that names the old month, the formula that
// carries on from the month before the last, and the year's sheet that leaves the new month out or reads another for it.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const FIELDS = ["North", "South", "Upper", "Lower"];
interface Month {
  readonly name: string;
  readonly title?: string;
  readonly from?: string;
}
/** A month's bales, by field, and what was carried over from the month it reads. */
function month({ name, title = `Bales in ${name} 2031`, from }: Month, k: number): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: title }]);
  s.line(3, 1, [{ v: "Field" }, { v: "Bales" }, { v: "Tonnes" }]);
  for (const [r, field] of FIELDS.entries()) s.line(4 + r, 1, [{ v: field }, { v: 31 + 7 * r + 3 * k }, { f: `B${4 + r}*0.25`, v: 8 + r }]);
  s.line(8, 1, [{ v: "Total" }, { f: "SUM(B4:B7)", v: 166 + 12 * k }, { f: "SUM(C4:C7)", v: 41 + 3 * k }]);
  s.line(9, 1, [{ v: "In the barn before" }, from === undefined ? { v: 12 } : { f: `${from}!B10`, v: 40 }]);
  s.line(10, 1, [{ v: "In the barn now" }, { f: "B8+B9", v: 60 }]);
  return s;
}
const SPRING: readonly Month[] = [{ name: "April" }, { name: "May", from: "April" }, { name: "June", from: "May" }];
/** The year's sheet: a row for each month, and the sheet that the row reads. */
function year(rows: readonly (readonly [string, string])[]): XSheet {
  const s = new XSheet("Year");
  s.line(1, 1, [{ v: "Month" }, { v: "Bales" }]);
  for (const [k, [name, reads]] of rows.entries()) s.line(2 + k, 1, [{ v: name }, { f: `${reads}!B8`, v: 100 + k }]);
  return s;
}
const FIRST = SPRING.map(({ name }) => [name, name] as const);
const book = (months: readonly Month[], rows: readonly (readonly [string, string])[]): string => bookFile("Bales.xlsx", [...months.map(month), year(rows)]);

async function said(months: readonly Month[], rows: readonly (readonly [string, string])[]): Promise<string[]> {
  const { text } = await runAo(["check", book(months, rows), "--against", book(SPRING, FIRST)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const JULY: Month = { name: "July", from: "June" };

describe("ao check on a sheet put beside others of its kind", () => {
  it("names a title that still names the sheet it was made from, and a formula that reads the sheet before that", async () => {
    const lines = await said([...SPRING, { name: "July", title: "Bales in June 2031", from: "May" }], [...FIRST, ["July", "July"]]);
    expect(lines).toEqual([
      '- sheet "July", A1: still names June, "Bales in June 2031", where the other sheets of its kind name themselves. Have it name July.',
      '- sheet "July", B9: reads May, as on June, and on each of the other sheets it reads the one before. Have it read June, or say in your reply why it reads May.',
    ]);
  });

  it("names the title that a second sheet has from the first, where they are named for two months, quarters or years", async () => {
    const two = async (name: string, title: string, first = "Q2 bales"): Promise<string[]> => {
      const old = month({ name: first, title: `The bales of ${first.replace(" bales", "")}, by field` }, 0);
      const { text } = await runAo(["check", bookFile("Bales.xlsx", [old, month({ name, title }, 1)]), "--against", bookFile("Bales.xlsx", [old])], { PATH: "" });
      return text.split("\n").filter((l) => l.startsWith("- "));
    };
    expect(await two("Q3 bales", "The bales of Q2, by field")).toEqual(['- sheet "Q3 bales", A1: its title is still that of Q2 bales, "The bales of Q2, by field". Have it say Q3 bales.']);
    expect(await two("Q3 bales", "The bales of Q3, by field")).toEqual([]);
    expect(await two("Q3 bales", "The bales of Q2 and of Q3")).toEqual([]);
    expect(await two("Q2 bales checked", "The bales of Q2, by field")).toEqual([]);
  });

  it("takes a heading for no title where it is one of a row of them by number", async () => {
    const grades = (name: string, more: number): XSheet => {
      const s = new XSheet(name);
      s.line(1, 1, [{ v: "Field" }, ...[1, 2, 3, 4, 5].map((n) => ({ v: `Grade ${n}` }))]);
      for (const [r, field] of FIELDS.entries()) s.line(2 + r, 1, [{ v: field }, ...[1, 2, 3, 4, 5].map((n) => ({ v: 7 * n + r + more }))]);
      return s;
    };
    const old = grades("Bales v4", 0);
    const { text } = await runAo(["check", bookFile("Bales.xlsx", [old, grades("Bales v5", 3)]), "--against", bookFile("Bales.xlsx", [old])], { PATH: "" });
    expect(text).not.toContain("its title is still that of");
  });

  it("names a summary that has each of the others and not the new one", async () => {
    expect(await said([...SPRING, JULY], FIRST)).toEqual([
      '- sheet "Year": it reads "April", "May" and "June", and nothing of the new sheet "July". Take it in there too, or say in your reply that it is not counted there.',
    ]);
  });

  it("does not ask a summary to take in a quarter that sums its months, an empty form or a plan for a month, and asks it for the next month's empty sheet", async () => {
    const withSheet = async (name: string, cell: (at: string, v: number) => XCell): Promise<string[]> => {
      const s = new XSheet(name);
      s.line(1, 1, [{ v: `Bales, ${name}` }]);
      s.line(3, 1, [{ v: "Field" }, { v: "Bales" }, { v: "Tonnes" }]);
      for (const [r, field] of FIELDS.entries()) s.line(4 + r, 1, [{ v: field }, cell(`B${4 + r}`, 100 + r), { f: `B${4 + r}*0.25`, v: 25 + r }]);
      s.line(8, 1, [{ v: "Total" }, { f: "SUM(B4:B7)", v: 406 }, { f: "SUM(C4:C7)", v: 101 }]);
      s.line(9, 1, [{ v: "In the barn before" }]);
      s.line(10, 1, [{ v: "In the barn now" }, { f: "B8+B9", v: 406 }]);
      const { text } = await runAo(["check", bookFile("Bales.xlsx", [...SPRING.map(month), s, year(FIRST)]), "--against", book(SPRING, FIRST)], { PATH: "" });
      return text.split("\n").filter((l) => l.includes("nothing of the new sheet"));
    };
    expect(await withSheet("Q2", (at, v) => ({ f: `April!${at}+May!${at}+June!${at}`, v }))).toEqual([]);
    expect(await withSheet("Blank month", () => ({ v: "" }))).toEqual([]);
    expect(await withSheet("June plan", (_, v) => ({ v }))).toEqual([]);
    expect(await withSheet("July", () => ({ v: "" }))).toHaveLength(1);
    expect(await withSheet("Barn", (_, v) => ({ v }))).toHaveLength(1);
  });

  it("names a row of the summary that reads another sheet than the one it is named for", async () => {
    expect(await said([...SPRING, JULY], [...FIRST, ["July", "June"]])).toEqual([
      '- sheet "Year", B5: it reads June beside the name July, and each of the others reads the sheet it is named for. Have it read July.',
    ]);
  });

  it("says nothing of a sheet made as the others are, nor of one of another kind", async () => {
    expect(await said([...SPRING, JULY], [...FIRST, ["July", "July"]])).toEqual([]);
    const notes = new XSheet("Notes");
    notes.line(1, 1, [{ v: "The field called Upper was cut twice in June." }]);
    const now = bookFile("Bales.xlsx", [...SPRING.map(month), notes, year(FIRST)]);
    const { text } = await runAo(["check", now, "--against", book(SPRING, FIRST)], { PATH: "" });
    expect(text.split("\n").filter((l) => /Year|still names|reads the/u.test(l))).toEqual([]);
  });
});
