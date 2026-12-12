// What a save says of a sheet it wrote that prints more than one page across is true of what lies past the first page,
// and its fixes help that. Rows of cells: one page wide, or the key column repeated, which cuts a text that runs past
// that column, as a title in A1 does, on the later pages. Only a chart: a repeated column does not help it, so one page
// wide or a move onto the first page. A Letter page holds 511.2 points across at Excel's Normal margins in portrait,
// 691.2 in landscape.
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
  it("is named for its chart, with one page wide or a move of the chart, and no repeated column", async () => {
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
        /Yields prints 2 pages across because chart 1 runs past the first page, which shows columns A to [A-Z]+; a repeated column does not help a chart: .*one page wide.*charts\.md/u.test(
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
  it.each([
    // 60 + 14 × 84 = 1236 points: one page wide comes to 55% in landscape, small type, so the repeated column first.
    ["small one page wide", 14, ["prints column A at the left", "one page wide"]],
    // 60 + 6 × 84 = 564 points: one page wide comes to 90%, so it comes first.
    ["readable one page wide", 6, ["one page wide", "prints column A at the left"]],
  ])(
    "offers its repeated column saying it cuts the title on the later pages, at a %s in its order",
    async (_what, n, order) => {
      const lines = await savedLines(trays(n), "Trays", "A14");
      const line = lines.find((l) => l.includes("only the first shows column A")) ?? "";
      expect({
        cut: /repeats column A on each page, though it cuts A1's text, which runs past column A/u.test(
          line,
        ),
        order: [...order].sort((a, b) => line.indexOf(a) - line.indexOf(b)),
      }).toEqual({ cut: true, order });
    },
  );
});
