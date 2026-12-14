// A workbook's look names a sheet whose printed pages hold no value, only formats or a table's empty rows, and a sheet
// that prints more than twenty pages, with the sheet, its pages and the lines of the folder that fix each: the empty
// rows deleted, which ends the table at its used rows, and a working sheet hidden. A sheet of one full page gets no
// note, nor does either sheet once its fix is saved. A stand-in soffice draws the pages.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

/** The last row of Orders that holds a value, and the last row of its table, whose rows past it are shaded only. */
const [LAST, TABLE_END] = [40, 300];

/** Orders: a table A1:C300 whose rows 2 to 40 hold seeds, the rest shaded and empty. */
function orders(): XSheet {
  const s = new XSheet("Orders");
  s.line(1, 1, [{ v: "Seed" }, { v: "Packets" }, { v: "Price" }]);
  for (let r = 2; r <= TABLE_END; r++) {
    const shade = { fill: "EEF3FA", border: "thin" } as const;
    s.line(
      r,
      1,
      r <= LAST
        ? [
            { v: `Seed lot ${r - 1}`, s: shade },
            { v: r * 2, s: shade },
            { v: r / 4, s: shade },
          ]
        : [{ s: shade }, { s: shade }, { s: shade }],
    );
  }
  s.tables.push({
    name: "SeedOrders",
    ref: `A1:C${TABLE_END}`,
    totals: false,
    columns: [{ name: "Seed" }, { name: "Packets" }, { name: "Price" }],
  });
  return s;
}

/** A sheet of `rows` rows of two numbers each. */
function numbers(name: string, rows: number): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Bed" }, { v: "Depth" }]);
  for (let r = 2; r <= rows + 1; r++) s.line(r, 1, [{ v: r }, { v: (r * 7) % 31 }]);
  return s;
}

const book = (): string =>
  written(
    "Seed orders.xlsx",
    writeXlsx({
      title: "Seed orders",
      sheets: [numbers("Summary", 10), orders(), numbers("Working", 1500)],
      names: [],
      date1904: false,
    }),
  );

/** The look's notes on printed pages: its lines that say a sheet prints N pages. */
async function notes(file: string): Promise<string[]> {
  const look = await runAo(["look", file], drawing([["1"], ["2"]]));
  expect(look.exit).toBe(0);
  return look.text.split("\n").filter((l) => /^sheet "[^"]+" prints \d+ pages/u.test(l));
}

describe("a workbook's printed pages", () => {
  it("are named where they hold no value or run past twenty, with the lines that fix them", async () => {
    const said = await notes(book());
    expect(said).toHaveLength(2);
    const [order, working] = [
      said.find((l) => l.includes('"Orders"')),
      said.find((l) => l.includes('"Working"')),
    ];
    // Orders prints its values on page 1 alone; every page after it holds only the table's shaded empty rows.
    const m =
      /^sheet "Orders" prints (\d+) pages; pages 2 to (\d+) hold no value, only formats/u.exec(
        order ?? "",
      );
    expect(m?.[1]).toBeDefined();
    expect(m?.[2]).toBe(m?.[1]);
    expect(order).toContain(`\`delete rows ${LAST + 1} to ${TABLE_END}\` in sheets/Orders.md`);
    expect(order).toContain("a table there ends at its used rows");
    expect(order).toContain("` · hidden` on its line in book.md");
    const w = /^sheet "Working" prints (\d+) pages, more than 20: /u.exec(working ?? "");
    expect(Number(w?.[1])).toBeGreaterThan(20);
    expect(working).toContain("` · hidden` on its line in book.md");
  });

  it("are not named once those lines are saved", async () => {
    const file = book();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    appendFileSync(
      join(`${file}.ao`, "sheets", "Orders.md"),
      `delete rows ${LAST + 1} to ${TABLE_END}\n`,
    );
    const bookMd = join(`${file}.ao`, "book.md");
    writeFileSync(
      bookMd,
      readFileSync(bookMd, "utf8").replace(/^(\d+\. Working)$/mu, "$1 · hidden"),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(await notes(file)).toEqual([]);
  });
});
