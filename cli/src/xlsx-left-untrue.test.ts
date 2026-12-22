// What a workbook save leaves untrue in words: a sentence in a cell, a note, a chart's title or a page's footer that
// quotes a figure or a day a cell showed before the save and does not now, whether the save wrote the cell or a formula
// worked it out anew. Named once with the words there and what to write; two cells with one figure are two things.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { withPart } from "./testing/book-part.ts";

afterEach(removeCopies);

const MONEY = { numFmt: "$#,##0" };

/** Sheet "Clay": four loads with their cost and a formula's total; sheet "Words": what is said of them. */
function yard(words: readonly string[], footer = ""): string {
  const clay = new XSheet("Clay");
  clay.line(1, 1, [{ v: "Load" }, { v: "Cost" }]);
  [
    ["Red", 14320],
    ["Grey", 6150],
    ["White", 6150],
    ["Slip", 980],
  ].forEach(([name = "", cost = 0], k) => clay.line(k + 2, 1, [{ v: name }, { v: cost, s: MONEY }]));
  clay.line(7, 1, [{ v: "All clay" }, { f: "SUM(B2:B5)", v: 27600, s: MONEY }]);
  clay.notes.push({ ref: "B7", author: "Ysolt Fenn", text: "Agrees with the book: $27,600 paid by June." });
  const said = new XSheet("Words");
  words.forEach((w, k) => said.put(k + 1, 1, { v: w }));
  const bytes = writeXlsx({ title: "Yard", sheets: [clay, said], names: [], date1904: false });
  const part = "xl/worksheets/sheet2.xml";
  return written(
    "Yard.xlsx",
    footer === ""
      ? bytes
      : withPart(bytes, part, "</sheetData>", `</sheetData><headerFooter><oddFooter>&amp;L${footer}&amp;RPage &amp;P</oddFooter></headerFooter>`),
  );
}

async function left(file: string, part: string, from: string, to: string, ...more: readonly (readonly [from: string, to: string])[]): Promise<string[]> {
  await runAo(["open", file], {});
  const path = join(`${file}.ao`, part);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(from);
  writeFileSync(path, [[from, to] as const, ...more].reduce((t, [a, b]) => t.replace(a, b), text));
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain("Saved Yard.xlsx");
  return saved.text.split("\n").filter((l) => /still stands in|was the sum of|makes |the record of versions/u.test(l));
}

const DAY = { numFmt: "d mmm yyyy" };
/** Sheet "Boats": hours of three skiffs at a price, each typed amount their product, under a typed sum; and a log of changes. */
function boats(log: readonly (readonly [string, number, string])[] = []): string {
  const s = new XSheet("Boats");
  s.line(1, 1, [{ v: "Skiff" }, { v: "Hours" }, { v: "Price" }, { v: "Amount" }]);
  [
    ["Wherry", 12, 140],
    ["Lugger", 8, 150],
    ["Punt", 20, 95],
  ].forEach(([name = "", h = 0, price = 0], k) =>
    s.line(k + 2, 1, [{ v: name }, { v: h }, { v: price, s: MONEY }, { v: Number(h) * Number(price), s: MONEY }]),
  );
  s.line(5, 1, [{ v: "Total" }, { v: 40 }, null, { v: 4780, s: MONEY }]);
  const sheets = [s];
  if (log.length > 0) {
    const l = new XSheet("Changes");
    l.line(1, 1, [{ v: "Version" }, { v: "Date" }, { v: "What changed" }]);
    log.forEach(([version, day, what], k) => l.line(k + 2, 1, [{ v: version }, { v: day, s: DAY }, { v: what }]));
    sheets.push(l);
  }
  return written("Yard.xlsx", writeXlsx({ title: "Yard", sheets, names: [], date1904: false }));
}

describe("words that quote a workbook's figure", () => {
  it("are named where the cell they quote shows another: a sentence, a footer and a note", async () => {
    const file = yard(["The yard spent $27,600 on clay.", "Red clay took $14,320 of it."], "Clay $27,600 in all");
    expect(await left(file, "sheets/Clay.md", "$14,320", "$13,620")).toEqual([
      '"$14,320", changed to "$13,620" in Clay!B2, still stands in Words!A2 ("Red clay took $14,320 of it."). Write "$13,620" there, unless it means another figure.',
      '"$27,600", changed to "$26,900" in Clay!B7, still stands in the note on Clay!B7 ("Agrees with the book: $27,600 paid by June."), the page header or footer of Words (book.md) ("Clay $27,600 in all Page &P") and Words!A1 ("The yard spent $27,600 on clay."). Write "$26,900" there, unless it means another figure.',
    ]);
  });

  it("are not named in a note the save wrote anew round the old figure", async () => {
    const told = ["Agrees with the book: $27,600 paid by June.", "Was $27,600, which agreed with the book; less $700 since."] as const;
    expect(await left(yard([]), "sheets/Clay.md", "$14,320", "$13,620", told)).toEqual([]);
  });

  it("are not named for another cell with the same figure, nor for one a row put in above only moved", async () => {
    const file = yard(["The yard spent $27,600 on clay."]);
    expect(await left(file, "sheets/Words.md", "A1: The yard", "insert 1 row after 0\nA1: Clay\nA2: The yard")).toEqual([]);
    const same = yard(["White clay took $6,150."]);
    expect((await left(same, "sheets/Clay.md", "$6,150", "$6,160")).filter((l) => l.startsWith('"$6,150"'))).toEqual([]);
  });

  it("are not named in the cells a merge covers, nor once for each cell of the row they stand in", async () => {
    const s = new XSheet("Skiffs");
    s.line(1, 1, [{ v: "Deck" }, { v: "Skiff" }, { v: "Hours" }]);
    ["Wherry", "Lugger", "Punt"].forEach((v, k) => s.line(k + 2, 1, [{ v: "Fore" }, { v }, { v: k + 2 }]));
    s.merges.push("A2:A4");
    const file = written("Yard.xlsx", writeXlsx({ title: "Yard", sheets: [s], names: [], date1904: false }));
    expect(await left(file, "sheets/Skiffs.md", "| Fore |", "| Bow |")).toEqual([]);
  });
});

describe("a figure someone worked out and typed", () => {
  it("is named where its row and its column no longer give it, with what they make now", async () => {
    expect(await left(boats(), "sheets/Boats.md", "| 12 | $140 |", "| 14 | $140 |")).toEqual([
      '"$1,680" in Boats!D2 ("Wherry | 14 | $140 | $1,680") was 12 times $140, and 14 times $140 makes $1,960. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
      '"40" in Boats!B5 ("Total | 40 | $4,780") was the sum of the rows from Boats!B2 to Boats!B4 and no longer is: they add up to 42. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
    ]);
  });

  it("is not named where a save wrote all three, or a formula gives it", async () => {
    const all = await left(boats(), "sheets/Boats.md", "| 20 | $95 | $1,900", "| 20 | $90 | $1,800");
    expect(all.filter((l) => l.includes("times"))).toEqual([]);
  });
});

describe("a sheet that logs a workbook's changes", () => {
  const LOG = [
    ["1.0", 43832, "First list"],
    ["1.1", 43892, "Punt put in"],
  ] as const;

  it("is named by its newest row where a figure changed and it has none for that", async () => {
    const lines = await left(boats(LOG), "sheets/Boats.md", "| 12 | $140 | $1,680", "| 10 | $168 | $1,680");
    expect(lines.at(-1)).toBe(
      'Changes!A3:C3 ("1.1 | 2 Mar 2020 | Punt put in"): the record of versions ends there, with no row for this work. Write one under it with the version, the date and what changed, or say in your reply that it has none.',
    );
  });

  it("is not named where a cell that was empty got its first figure", async () => {
    expect(await left(boats(LOG), "sheets/Boats.md", "| Total | 40 |  |", "| Total | 40 | $119.50 |")).toEqual([]);
  });
});
