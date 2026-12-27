// A long line over or under a table, in one of the table's narrow columns and cut off by a cell on its row, is not told
// to widen that column, which spoils the table, nor to wrap in it, which makes its row many lines tall: on a row that
// holds nothing else it runs on over the table's columns, in lines where it is longer than they are wide. A cell of the
// table itself, and a text a little wider than its column, are told the width as before.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Owed": a title in A1, a table in A4:D9 whose code column A is 8 wide, B 22, C and D 12; 54 across. */
function owed(): string {
  const s = new XSheet("Owed");
  s.cols.push({ min: 1, max: 1, width: 8 }, { min: 2, max: 2, width: 22 }, { min: 3, max: 4, width: 12 });
  const bold = { font: { bold: true } };
  s.line(1, 1, [{ v: "Medlar Boats: owed" , s: bold }]);
  s.line(4, 1, ["Code", "Renter", "Owed", "Late"].map((v) => ({ v, s: bold })));
  for (let r = 5; r <= 9; r++) s.line(r, 1, [{ v: `C${r}` }, { v: "Quince Rowers" }, { v: r * 100.5 }, { v: r + 11 }]);
  return bookFile("Owed.xlsx", [s]);
}

/** What the receipt says of text cut off after a save that adds `lines`. */
async function cut(...lines: string[]): Promise<string[]> {
  const file = owed();
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Owed.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text.split("\n").filter((l) => l.includes("cut off by"));
}

const SHORT = "A2: Counted from the due date of every renter's bill";
const LONG = "A2: Counted from the due date of each bill, the bill date plus the days that renter has to pay.";

describe("a long line over a table's narrow column, cut off by a cell on its row", () => {
  it("is told to stand on a row that holds nothing else", async () => {
    expect(await cut(SHORT, "C2: As at", "D2: 2026-10-31")).toEqual([
      "- Owed column A: A2, which this save wrote, shows its text cut off by a filled cell past the empty ones it runs over; it stands over the table A4:D9, whose column A stays 8 wide: on a row that holds nothing else it shows whole",
    ]);
  });

  it("is told to stand there in lines, where it is longer than the table is wide", async () => {
    const [line = ""] = await cut(LONG, "B2: As at 31 October");
    expect(line).toContain("cut off by the next cell; it stands over the table A4:D9, whose column A stays 8 wide: in 2 lines of at most ");
    expect(line).toMatch(/ characters, each on a row that holds nothing else, it shows whole$/u);
    expect(Number(/at most (\d+)/u.exec(line)?.[1])).toBeGreaterThan(45);
  });

  it("is told so under the table too", async () => {
    const [line = ""] = await cut(SHORT.replace("A2", "A12"), "B12: As at 31 October");
    expect(line).toContain("it stands under the table A4:D9, whose column A stays 8 wide: on a row that holds nothing else it shows whole");
  });

  it("is told to stand at the right of its cell, a label with its value in the next one and room before it", async () => {
    const [line = ""] = await cut("C12: Total owed at the year's end", "D12: 3517.5");
    expect(line).toBe(
      "- Owed column C: C12, which this save wrote, shows its text cut off by the next cell; it stands under the table A4:D9, whose column C stays 12 wide: aligned right, it runs on over the empty cells before it and shows whole",
    );
    expect((await cut("B12: Counted", "C12: Total owed at the year's end", "D12: 3517.5"))[0]).toMatch(/the next cell; width \d+ shows it whole/u);
  });

  it("shows whole once it stands so", async () => {
    expect(await cut(SHORT)).toEqual([]);
  });
});

describe("a text cut off that is told the width that shows it", () => {
  it("in a row of the table, and of no wrap where that would break a word of it", async () => {
    const [line = ""] = await cut("A10: The harbour's own account", "B10: Quince Rowers", "C10: 12", "D10: 3");
    expect(line).toMatch(/width \d+ shows it whole \(it is 8\): set A \d+ on format\.md's widths line$/u);
    const [short = ""] = await cut("A10: The slip's own bill", "B10: Quince Rowers", "C10: 12", "D10: 3");
    expect(short).toMatch(/width \d+ shows it whole \(it is 8\): set A \d+ on format\.md's widths line, or wrap it$/u);
  });

  it("over a table, where a little more width shows it", async () => {
    const [line = ""] = await cut("A2: As counted", "B2: on 31 October");
    expect(line).toMatch(/width 1\d shows it whole \(it is 8\): set A 1\d on format\.md's widths line, or wrap it$/u);
  });
});
