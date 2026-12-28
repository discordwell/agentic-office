// The look a format.md line gives a row the same save adds right under a block is the look the row has in the saved
// file, over the one it takes from the row above it; where the line says nothing, the row above gives its look. The
// looks are read from the saved file.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const DAY: XStyle = { numFmt: "mmm yyyy", fill: "EEEEEE" };
const COUNT: XStyle = { numFmt: "#,##0", fill: "EEEEEE" };

/** Sheet "Withies": a plot, the day it was cut and its bundles on rows 2 to 5, filled, under a bold header. */
function withies(): string {
  const s = new XSheet("Withies");
  s.cols.push({ min: 1, max: 3, width: 16 });
  s.line(1, 1, ["Plot", "Cut", "Bundles"].map((v) => ({ v, s: { font: { bold: true } } })));
  [48000, 48031, 48059, 48090].forEach((day, k) =>
    s.line(k + 2, 1, [{ v: `Plot ${k + 1}`, s: { fill: "EEEEEE" } }, { v: day, s: DAY }, { v: 1100 + k, s: COUNT }]),
  );
  return bookFile("Withies.xlsx", [s]);
}

/** The book saved with `rows` under its last row and `looks` in format.md, after `change` to that file. */
async function saved(rows: string, looks: string, change = (t: string): string => t): Promise<string> {
  const file = withies();
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  appendFileSync(join(`${file}.ao`, "sheets", "Withies.md"), rows);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, change(readFileSync(format, "utf8")) + looks);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The look of each cell of row `row`: its number format, bold and its fill. */
function looks(file: string, row: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [1, 2, 3].map((col) => {
    const c = m.model.sheets[0]?.cells.get(row, col);
    const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
    return [k?.numberFormat.code, k?.font.bold === true ? "bold" : "", k?.fill ?? ""].filter((w) => w).join(" ");
  });
}

describe("a row a save adds right under a block", () => {
  it("has the look its own format.md lines give it, and the row above's where they say nothing", async () => {
    const file = await saved("6 | Total |  | =SUM(C2:C5)\n", "A6:C6: bold · fill FFFF00\nC6: number 0.00\n");
    expect(looks(file, 6)).toEqual([
      "General bold FFFF00",
      "mmm yyyy bold FFFF00",
      "0.00 bold FFFF00",
    ]);
  });

  it("has the look of a line widened over it with other words", async () => {
    const file = await saved("6 | Plot 5 | 2031-10-01 | 1,104\n7 | Plot 6 | 2031-11-01 | 1,105\n", "", (t) => {
      expect(t).toMatch(/^B2:B5: number mmm yyyy/mu);
      return t.replace(/^B2:B5: number mmm yyyy/mu, "B2:B7: number yyyy-mm-dd");
    });
    for (const row of [2, 5, 6, 7])
      expect(looks(file, row)).toEqual(["General EEEEEE", "yyyy-mm-dd EEEEEE", "#,##0 EEEEEE"]);
  });
});
