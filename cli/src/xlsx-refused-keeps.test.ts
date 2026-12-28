// A line a workbook save refuses deletes nothing: only a removed line deletes a sheet. A book.md line with a word no
// form takes is refused with that word, and its sheet stays in the file. charts.md's case is in
// xlsx-chart-looks.test.ts.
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

function sheet(name: string): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Item" }, { v: "Amount" }]);
  s.line(2, 1, [{ v: "Paper" }, { v: 12 }]);
  return s;
}

const sheetNames = (file: string): string[] => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.map((s) => s.name);
};

describe("a line a workbook save refuses", () => {
  it("leaves the sheet its book.md line names", async () => {
    const file = bookFile("Two.xlsx", [sheet("First"), sheet("Second")]);
    await runAo(["open", file], NO_RENDERER);
    const path = join(`${file}.ao`, "book.md");
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^2\. Second$/mu);
    writeFileSync(path, text.replace(/^2\. Second$/mu, "2. Second · fit to page"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toMatch(/"fit to page" is no word of a sheet's line/u);
    expect(sheetNames(file)).toEqual(["First", "Second"]);
  });
});
