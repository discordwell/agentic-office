// A list with filter buttons and a total right under it. Rows a save puts in between the list's last row and the
// total are outside the buttons' range: the receipt names those rows alone, and its line leaves the total out, as a
// sort would move a total inside the range. Rows put in among the list's rows are inside the range already, and a row
// typed under the total belongs to no list: neither gets a line.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const NEW = "+ | Ramekin | 4\n+ | Tureen | 6\n";

/** Sheet "Larder" with a title in row 1: filter buttons on A3:B7, four crocks and their total in row 8. */
function larder(): string {
  const s = new XSheet("Larder");
  s.line(1, 1, [{ v: "What the lower shelf holds" }]);
  s.line(3, 1, [{ v: "Crock" }, { v: "Outlay" }]);
  for (let r = 4; r <= 7; r++) s.line(r, 1, [{ v: `Cruet ${r - 3}` }, { v: r }]);
  s.line(8, 1, [{ v: "Total" }, { f: "SUM(B4:B7)", v: 22 }]);
  s.autoFilter = "A3:B7";
  return written("Larder.xlsx", writeXlsx({ title: "Larder", sheets: [s], names: [], date1904: false }));
}

/** Saves the sheet with `lines` under its line of `row`: the workbook, and the receipt's lines on the buttons' range. */
async function saved(row: string, lines: string): Promise<{ file: string; said: string[] }> {
  const file = larder();
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Larder.md");
  const was = readFileSync(path, "utf8");
  const now = was.replace(new RegExp(`^${row}\\b.*\\n`, "mu"), (m) => m + lines);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return { file, said: r.text.split("\n").filter((l) => l.includes("filter buttons' range")) };
}

it("names the rows put in above the total, and its line leaves the total out", async () => {
  const { file, said } = await saved("7", NEW);
  expect(said).toHaveLength(1);
  expect(said[0]).toContain("rows 8 to 9, filled, right below A3:B7, are not in the filter buttons' range A3:B7");
  expect(said[0]).toContain("`# filter buttons on A3:B9`");
  const path = join(`${file}.ao`, "sheets/Larder.md");
  writeFileSync(path, readFileSync(path, "utf8").replace("on A3:B7", "on A3:B9"));
  const again = await runAo(["save", file], NO_RENDERER);
  expect(again.text).toContain("now cover Larder!A3:B9");
  expect(again.text).not.toContain("filter buttons' range");
});

it("says nothing of rows put in among the list's own, whose range grows by itself", async () => {
  expect((await saved("5", NEW)).said).toEqual([]);
});

it("says nothing of rows put in above the header, which move the list and its total", async () => {
  expect((await saved("A1", "insert 2 rows after 1\n")).said).toEqual([]);
});

it("says nothing of a row typed under the total", async () => {
  expect((await saved("8", "9 | Trivet | 1\n")).said).toEqual([]);
});
