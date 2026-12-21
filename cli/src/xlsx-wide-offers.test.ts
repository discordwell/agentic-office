// What a save says of a sheet it wrote that prints more than one page across is true of what lies past the first page,
// and the one fix it names helps that. Rows of cells: one page wide where the type stays readable, else the key
// column repeated, which cuts a text that runs past that column, as a title in A1 does, on the later pages. Only a
// chart: a repeated column does not help it, so one page wide. Text that runs past the last value and sets the width:
// wrapping it first, the fix for the sheet so wrapped. A Letter page holds 511.2 points across at Excel's Normal
// margins in portrait, 691.2 in landscape; a column at Excel's default width prints 50.25 points.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The save's lines about `sheet` after one cell added under its rows, which makes the save write it. */
async function savedLines(file: string, sheet: string, cell: string): Promise<string[]> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", `${sheet}.md`);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${cell}: Checked\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return saved.text.split("\n").filter((l) => l.includes(`${sheet} prints`));
}

describe("a sheet whose rows fit the first page across and whose chart lies past it", () => {
  it("is named for its chart, with one page wide, and no repeated column", async () => {
    // Columns at Excel's default width (50.25 points in print): A:J on page 1; the chart spans H2 to O17.
    const s = new XSheet("Yields");
    s.line(1, 1, [{ v: "Plot" }, { v: "Yield" }]);
    const yields = [12, 15, 9, 20, 17, 11, 14, 18];
    yields.forEach((v, i) => s.line(i + 2, 1, [{ v: `P${i + 1}` }, { v }]));
    s.chart = {
      title: "Yield by plot",
      from: [7, 1],
      to: [14, 16],
      series: [{ name: "Yields!$B$1", cat: "Yields!$A$2:$A$9", val: "Yields!$B$2:$B$9" }],
      cache: [{ cat: yields.map((_, i) => `P${i + 1}`), val: yields }],
      fill: "4472C4",
    };
    const file = written(
      "Yields.xlsx",
      writeXlsx({ title: "Yields", sheets: [s], names: [], date1904: false }),
    );
    const lines = await savedLines(file, "Yields", "A11");
    expect({
      rows: lines.some((l) => l.includes("prints its rows across")),
      repeat: lines.some((l) => l.includes("at the left of each page`")),
      chart: lines.some((l) =>
        /Yields prints 2 pages across because chart 1 runs past the first page, which shows columns A to [A-Z]+; a repeated column does not help a chart, so if the person wants it on paper, ` · one page wide` on its line in book\.md/u.test(
          l,
        ),
      ),
    }).toEqual({ rows: false, repeat: false, chart: true });
  });
});

/**
 * Sheet "Trays": a title in A1 that runs over the empty cells beside it, the key column A 10 wide (60 points in print)
 * and `n` columns 14 wide (84 points) headed in row 2, over ten rows, frozen below row 2 and right of column A.
 */
function trays(n: number): string {
  const s = new XSheet("Trays");
  s.cols.push({ min: 1, max: 1, width: 10 }, { min: 2, max: n + 1, width: 14 });
  s.line(1, 1, [{ v: "Spring weighings of the drying trays, tray by tray" }]);
  s.line(2, 1, [{ v: "Tray" }, ...Array.from({ length: n }, (_, k) => ({ v: `Tally ${k + 1}` }))]);
  for (let r = 3; r <= 12; r++)
    s.line(r, 1, [
      { v: `Tray ${r - 2}` },
      ...Array.from({ length: n }, (_, k) => ({ v: r * 10 + k })),
    ]);
  s.freeze = { rows: 2, cols: 1 };
  return written(
    "Trays.xlsx",
    writeXlsx({ title: "Trays", sheets: [s], names: [], date1904: false }),
  );
}

describe("a wide sheet whose column A holds a title that runs past it", () => {
  it("names its repeated column, saying it cuts the title on the later pages, where one page wide is small type", async () => {
    // 60 + 14 × 84 = 1236 points: one page wide comes to 55% in landscape, small type.
    const lines = await savedLines(trays(14), "Trays", "A14");
    const line = lines.find((l) => l.includes("only the first shows column A")) ?? "";
    expect({
      cut: /if the person wants it on paper, ` · prints column A at the left of each page` repeats column A on each page, though it cuts A1's text, which runs past column A/u.test(
        line,
      ),
      oneWide: line.includes("one page wide"),
    }).toEqual({ cut: true, oneWide: false });
  });

  it("names one page wide where its type stays readable, and no repeated column", async () => {
    // 60 + 6 × 84 = 564 points: one page wide comes to 90%.
    const lines = await savedLines(trays(6), "Trays", "A14");
    const line = lines.find((l) => l.includes("only the first shows column A")) ?? "";
    expect({
      oneWide: line.includes("if the person wants it on paper, ` · one page wide` on its line in book.md"),
      repeat: line.includes("at the left of each page"),
    }).toEqual({ oneWide: true, repeat: false });
  });
});

/** A remark of about 450 points in Calibri 11, wider than any column here and than a page's room left. */
const REMARK =
  "Recounted twice after the lid came loose; the second count matched the slip line by line.";

/**
 * A sheet `name`: the key column A 10 wide (60 points in print), `n` columns 14 wide (84 points), then a remarks
 * column 16 wide (96 points) whose row 4 holds REMARK, which runs past it over the empty cells beside; frozen right of
 * column A.
 */
function remarks(name: string, n: number): string {
  const s = new XSheet(name);
  const last = n + 2;
  s.cols.push(
    { min: 1, max: 1, width: 10 },
    { min: 2, max: n + 1, width: 14 },
    { min: last, max: last, width: 16 },
  );
  const counts = (r: number): { v: number }[] =>
    Array.from({ length: n }, (_, k) => ({ v: r * 7 + k }));
  s.line(1, 1, [
    { v: "Bin" },
    ...Array.from({ length: n }, (_, k) => ({ v: `Count ${k + 1}` })),
    { v: "Remarks" },
  ]);
  for (let r = 2; r <= 9; r++)
    s.line(r, 1, [{ v: `Bin ${r - 1}` }, ...counts(r), { v: r === 4 ? REMARK : "Fine" }]);
  s.freeze = { rows: 1, cols: 1 };
  return written(
    `${name}.xlsx`,
    writeXlsx({ title: name, sheets: [s], names: [], date1904: false }),
  );
}

describe("a wide sheet whose width a text past its last value sets", () => {
  it("is named, with wrapping that text first, where the text alone takes it past the first page", async () => {
    // 60 + 4 × 84 + 96 = 492 points fit one page; F4's remark runs past F onto a second.
    const [line = ""] = await savedLines(remarks("Shelves", 4), "Shelves", "A11");
    expect({
      named: line.includes("Shelves prints 2 pages across because F4's text runs to column"),
      wrap: line.includes("`wrap` on a line for column F's cells in format.md"),
      wrapped: line.endsWith("so the sheet prints one page across"),
    }).toEqual({ named: true, wrap: true, wrapped: true });
  });

  it("is named for its rows, its fix for the sheet with that text wrapped", async () => {
    // A:F on page 1 (480 points); G:I (264) and the remark's run on pages 2 and 3. Wrapped, A:I is 744 points: 2 pages,
    // and one page wide is 511.2 / 744, 68%, in portrait, small type, so the key column repeated is the fix.
    const [line = ""] = await savedLines(remarks("Tallies", 7), "Tallies", "A11");
    expect({
      rows: line.includes(
        "Tallies prints its rows across 3 pages, and only the first shows column A;",
      ),
      wrap: line.includes("`wrap` on a line for column I's cells in format.md"),
      wrapped: line.includes("so the sheet prints 2 pages across; after that,"),
      oneWide: line.includes("one page wide"),
      repeat: line.includes(
        "after that, ` · prints column A at the left of each page` repeats column A on each page",
      ),
    }).toEqual({ rows: true, wrap: true, wrapped: true, oneWide: false, repeat: true });
  });
});
