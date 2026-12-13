// A sheet the request fills that prints several pages across, its own old set-up included, is set to read on paper,
// not offered: the save names the one fix to set without asking, never a choice to put to the user. One page wide is
// the fix where its type stays readable (70% or more, turned to landscape where portrait is faint); else its key
// column repeated on each page. A Letter page holds 511.2 points across at Excel's Normal margins in portrait, 691.2
// in landscape; a column 10 wide prints 60 points, one 14 wide 84.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Hives": a key column A 10 wide, then `n` columns 14 wide headed in row 1, over 12 rows, frozen at B2. */
function hives(n: number): string {
  const s = new XSheet("Hives");
  s.cols.push({ min: 1, max: 1, width: 10 }, { min: 2, max: n + 1, width: 14 });
  s.line(1, 1, [{ v: "Hive" }, ...Array.from({ length: n }, (_, k) => ({ v: `Frame ${k + 1}` }))]);
  for (let r = 2; r <= 13; r++)
    s.line(r, 1, [{ v: `Hive ${r - 1}` }, ...Array.from({ length: n }, (_, k) => ({ v: r + k }))]);
  s.freeze = { rows: 1, cols: 1 };
  return written(
    "Hives.xlsx",
    writeXlsx({ title: "Hives", sheets: [s], names: [], date1904: false }),
  );
}

/** The save's line about Hives' width after one cell added under its rows. */
async function wideLine(file: string): Promise<string> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Hives.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nA15: Checked\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return saved.text.split("\n").find((l) => l.includes("Hives prints its rows across")) ?? "";
}

describe("a wide sheet the save wrote, wide before it too", () => {
  it("is named with one page wide in landscape to set without asking, where its type stays readable", async () => {
    // 60 + 11 × 84 = 984 points: 52% in portrait, faint, so landscape, 691.2 / 984 = 70%.
    const line = await wideLine(hives(11));
    expect({
      set: line.includes(
        "set it without asking: ` · one page wide · landscape` on its line in book.md prints it one page across at about 70%",
      ),
      choice: line.includes(", or "),
      repeat: line.includes("at the left of each page"),
    }).toEqual({ set: true, choice: false, repeat: false });
  });

  it("is named with its key column repeated to set without asking, where one page wide is small type", async () => {
    // 60 + 14 × 84 = 1236 points: one page wide is 691.2 / 1236 = 56% in landscape.
    const line = await wideLine(hives(14));
    expect({
      set: line.includes(
        "set it without asking: ` · prints column A at the left of each page` repeats column A on each page",
      ),
      choice: line.includes(", or "),
      oneWide: line.includes("one page wide"),
    }).toEqual({ set: true, choice: false, oneWide: false });
  });
});
