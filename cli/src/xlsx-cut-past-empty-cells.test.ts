// Text a save wrote that runs over the empty cells beside it and is cut off by a filled cell further along is named
// as text cut off, with the width its own column needs beside those empty cells: only text cut off by the very next
// cell was named, so a label cut three columns on was taken without a word.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LABEL =
  "levy on carts crossing the north bridge, counted from the day the notice is served (section 7.2)";

/** Sheet "Levies": column A 14 wide, B to D 10 each, E 12, and a header row. */
function levies(): XSheet {
  const s = new XSheet("Levies");
  s.cols.push({ min: 1, max: 1, width: 14 }, { min: 2, max: 4, width: 10 });
  s.cols.push({ min: 5, max: 5, width: 12 });
  s.line(1, 1, [{ v: "Pontage" }]);
  s.line(1, 5, [{ v: "Cartage" }]);
  return s;
}

/** The workbook opened, A3 written with the label and `cells` beside it, saved: the receipt and the sheet file. */
async function written(cells: string): Promise<{ receipt: string; sheet: string }> {
  const file = bookFile("Levies.xlsx", [levies()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Levies.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}A3: ${LABEL}\n${cells}`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { receipt: r.text, sheet: readFileSync(sheet, "utf8") };
}

describe("text a save wrote that runs over empty cells", () => {
  it("is named as cut off where a filled cell further along stops it", async () => {
    const { receipt, sheet } = await written("E3: 41\n");
    expect(receipt).toContain(
      "Levies column A: A3, which this save wrote, shows its text cut off by a filled cell past the empty ones",
    );
    // B3:D3 give it 30 of the width it needs, so its own column needs that much less than the whole text.
    const width = Number(/; width (\d+) shows it whole \(it is 14\)/u.exec(receipt)?.[1]);
    const whole = Number(/\(width 14, needs (\d+)\)/u.exec(sheet)?.[1]);
    expect(width).toBe(whole);
    expect(width).toBeGreaterThan(14);
    expect(width).toBeLessThan(LABEL.length - 30);
    expect(sheet).toMatch(/^# too narrow in print: A 1 texts cut off by a filled cell past empty ones /mu);
  });

  it("is not named where nothing further along stops it", async () => {
    const { receipt, sheet } = await written("");
    expect(receipt).not.toContain("cut off");
    expect(sheet).not.toContain("too narrow in print");
  });
});
