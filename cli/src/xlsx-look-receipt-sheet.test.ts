// In a workbook of two sheets or more, a receipt line for a format.md line names the sheet its look went on, as the
// line itself names only cells: a look under the wrong sheet's heading shows there. One sheet's lines name none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

function sheet(name: string, word: string): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: word }, { v: 3 }]);
  return s;
}

it("names each format.md line's sheet", async () => {
  const file = bookFile("Tillers.xlsx", [sheet("Furrows", "emmer"), sheet("Headlands", "sainfoin")]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  const had = readFileSync(format, "utf8");
  writeFileSync(
    format,
    had
      .replace(/^## Furrows$/mu, "## Furrows\nA1: bold")
      .replace(/^## Headlands$/mu, "## Headlands\nB1: italic"),
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(/^- format\.md line \d+: bold \(sheet Furrows\)$/mu);
  expect(saved.text).toMatch(/^- format\.md line \d+: italic \(sheet Headlands\)$/mu);
});

it("names no sheet in a workbook of one sheet", async () => {
  const file = bookFile("Tillers.xlsx", [sheet("Furrows", "emmer")]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, readFileSync(format, "utf8").replace(/^## Furrows$/mu, "## Furrows\nA1: bold"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(/^- format\.md line \d+: bold$/mu);
});
