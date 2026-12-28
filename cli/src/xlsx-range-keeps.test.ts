// A block's column formula changed on its range line writes the cells that held the formula. A cell under the line
// that showed a value of its own keeps it, and the receipt names it with the formula to write for it; emptied or
// written `→` in its row in the same save, or given that formula in a later one, it takes the line's formula. The
// folder lays the column out as runs of the formula around the cell, so `→` in a later save has no line to take.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Gauges": six gauges, their reading and their target, and the gap worked out down D, typed over on row 5. */
function gauges(): XSheet {
  const s = new XSheet("Gauges");
  s.line(1, 1, ["Gauge", "Reading", "Target", "Gap"].map((v) => ({ v })));
  const rows: [string, number, number][] = [
    ["North", 41, 40],
    ["East", 52, 50],
    ["South", 30, 33],
    ["West", 64, 60],
    ["Hill", 25, 21],
    ["Ford", 17, 17],
  ];
  rows.forEach(([gauge, reading, target], k) => {
    const r = k + 2;
    s.line(r, 1, [
      { v: gauge },
      { v: reading },
      { v: target },
      r === 5 ? { v: "under repair" } : { f: `B${r}-C${r}`, v: reading - target },
    ]);
  });
  return s;
}

/** Column D of the saved sheet, rows 2 to 7: a formula as written with its stored value, else the value. */
function gaps(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 3, 4, 5, 6, 7].map((row) => {
    const c = s?.cells.get(row, 4);
    const v = c?.cached;
    const shown =
      v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Gauges.md");

/** The sheet file with each [from, to] run of lines replaced, saved with the exit given: the receipt. */
async function saved(file: string, swaps: readonly [string, string][], exit = 0): Promise<string> {
  let text = readFileSync(sheetPath(file), "utf8");
  for (const [from, to] of swaps) {
    expect(text).toContain(`\n${from}\n`);
    text = text.replace(`\n${from}\n`, `\n${to}\n`);
  }
  writeFileSync(sheetPath(file), text);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(exit);
  return r.text;
}

const ROW5 = "5 | West | 64 | 60 | under repair";
/** Column D as the folder shows it, its two runs of the formula around D5, written as one line over all six rows. */
const RANGE: [string, string] = ["D2:D4: =B2-C2\nD6:D7: =B6-C6", "D2:D7: =ROUND(B2-C2,1)"];

describe("a column formula changed on its range line", () => {
  it("keeps the value a cell under it showed of its own, and the receipt names it", async () => {
    const file = bookFile("Gauges.xlsx", [gauges()]);
    await runAo(["open", file], NO_RENDERER);
    expect(readFileSync(sheetPath(file), "utf8")).toContain(`\n${ROW5}\n`);
    const receipt = await saved(file, [RANGE]);
    expect(gaps(file)).toEqual([
      "=ROUND(B2-C2,1) → 1",
      "=ROUND(B3-C3,1) → 2",
      "=ROUND(B4-C4,1) → -3",
      "under repair",
      "=ROUND(B6-C6,1) → 4",
      "=ROUND(B7-C7,1) → 0",
    ]);
    expect(receipt).toContain(
      'D5 keeps its own value "under repair": to give it the formula too, write =ROUND(B5-C5,1) for it in its row',
    );
    // In a later save no range line covers D5, so `→` there is refused and the file keeps its value.
    const arrow = "5 | West | 64 | 60 | →";
    const refused = await saved(file, [[ROW5, arrow]], 1);
    expect(refused).toContain("no range line covers D5");
    expect(gaps(file)[3]).toBe("under repair");
    // What the receipt says to write gives the cell the formula in the next save.
    await saved(file, [[arrow, "5 | West | 64 | 60 | =ROUND(B5-C5,1)"]]);
    expect(gaps(file)[3]).toBe("=ROUND(B5-C5,1) → 4");
  });

  it.each([
    ["empties", "5 | West | 64 | 60 |"],
    ["writes → in", "5 | West | 64 | 60 | →"],
  ])("fills a cell of its own value that the same save %s in its row", async (_, row) => {
    const file = bookFile("Gauges.xlsx", [gauges()]);
    await runAo(["open", file], NO_RENDERER);
    const receipt = await saved(file, [RANGE, [ROW5, row]]);
    expect(gaps(file)).toEqual([
      "=ROUND(B2-C2,1) → 1",
      "=ROUND(B3-C3,1) → 2",
      "=ROUND(B4-C4,1) → -3",
      "=ROUND(B5-C5,1) → 4",
      "=ROUND(B6-C6,1) → 4",
      "=ROUND(B7-C7,1) → 0",
    ]);
    expect(receipt).not.toContain("keeps its own value");
  });
});
