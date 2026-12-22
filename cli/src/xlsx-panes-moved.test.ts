// Frozen panes beside rows and columns a save puts in or takes out: the header stays frozen under a title put over it,
// and what scrolls starts right under the frozen rows, where a row or column put in there was out of sight as the file
// opened, the panes' count and their first scrolled cell no longer agreeing.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

function sheetXml(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const part = opened.ok ? partXml(opened.doc, "/xl/worksheets/sheet1.xml" as PartName) : undefined;
  return part?.ok === true ? part.xml.text : "";
}

/** Sheet "Weirs", a list of eight weirs under its header, frozen as asked and saved after `lines` in its sheet file. */
async function saved(rows: number, cols: number, ...lines: string[]): Promise<{ file: string; pane: string }> {
  const s = new XSheet("Weirs");
  s.freeze = { rows, cols };
  s.line(1, 1, [{ v: "Weir" }, { v: "River" }, { v: "Height" }]);
  for (let row = 2; row <= 9; row++) s.line(row, 1, [{ v: `Weir ${row}` }, { v: "Teme" }, { v: row / 2 }]);
  const file = bookFile("Weirs.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Weirs.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const pane = /<pane [^>]*>/u.exec(sheetXml(file))?.[0] ?? "";
  const of = (name: string): string => new RegExp(`${name}="([^"]*)"`, "u").exec(pane)?.[1] ?? "0";
  return { file, pane: `${of("ySplit")} rows, ${of("xSplit")} columns, then ${of("topLeftCell")}` };
}

describe("frozen panes", () => {
  it.each<[string, number, number, string, string]>([
    ["a title put over the header is frozen with it", 1, 0, "insert 2 rows after 0", "3 rows, 0 columns, then A4"],
    ["a new first row under the header is in sight", 1, 0, "insert 1 row after 1", "1 rows, 0 columns, then A2"],
    ["a row put in further down moves none", 1, 0, "insert 1 row after 4", "1 rows, 0 columns, then A2"],
    ["a row put in among the frozen ones is frozen", 3, 0, "insert 1 row after 1", "4 rows, 0 columns, then A5"],
    ["a frozen row taken out leaves the others", 3, 0, "delete row 2", "2 rows, 0 columns, then A3"],
    ["the header taken out leaves one row", 1, 0, "delete row 1", "1 rows, 0 columns, then A2"],
    ["a column put in right of the frozen ones is in sight", 1, 2, "insert 1 column after B", "1 rows, 2 columns, then C2"],
    ["a column put in among the frozen ones is frozen", 1, 2, "insert 1 column after A", "1 rows, 3 columns, then D2"],
    ["a frozen column taken out leaves the others", 1, 2, "delete column B", "1 rows, 1 columns, then B2"],
    ["a new first column is in sight where rows alone are frozen", 1, 0, "insert 1 column before A", "1 rows, 0 columns, then A2"],
    ["a block of rows put over the header leaves the panes", 1, 0, "insert 12 rows after 0", "1 rows, 0 columns, then A2"],
  ])("%s", async (_, rows, cols, line, want) => {
    expect((await saved(rows, cols, line)).pane).toBe(want);
  });

  it("are laid out in book.md as they are now", async () => {
    const { file } = await saved(1, 0, "insert 2 rows after 0", "A1: Weirs of the Teme");
    await runAo(["open", file], NO_RENDERER);
    expect(readFileSync(join(`${file}.ao`, "book.md"), "utf8")).toContain("frozen at A4");
  });
});
