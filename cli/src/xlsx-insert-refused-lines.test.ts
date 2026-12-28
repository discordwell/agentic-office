// An insert line a save cannot make, with a line under it that no save can write either, in a save that writes other
// lines. The line names its new row by a number that is another row's in the folder laid out anew: what the folder
// keeps of both, set right and saved, writes over none of the rows that stand.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it.each([
  ["no other insert", ""],
  ["another insert above it", "insert 1 row after 2\nA3: Rudder\nB3: 5\n"],
])("what the folder keeps of a refused insert writes over no row once set right: %s", async (_, above) => {
  const s = new XSheet("Loft");
  s.line(1, 1, [{ v: "Thing" }, { v: "Since" }]);
  ["Rope", "Oar", "Keel", "Sail"].forEach((n, k) => s.line(k + 2, 1, [{ v: n }, { v: 10 * (k + 1) }]));
  const file = bookFile("Loft.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Loft.md");
  const lines = `D1: Seen\n${above}insert 2000000 rows after 4\nA5: Mast\nB5: 2031-02-30\n`;
  writeFileSync(path, `${readFileSync(path, "utf8")}${lines}`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(/B5: 2031-02-30: 2031-02-30 is no date/u);
  const laid = readFileSync(path, "utf8");
  writeFileSync(path, laid.replace("2031-02-30", "2031-03-02").replace("2000000 rows", "1 row"));
  await runAo(["save", file], NO_RENDERER);
  const now = readFileSync(path, "utf8");
  for (const row of ["Rope | 10", "Oar | 20", "Keel | 30", "Sail | 40"]) expect(now).toContain(row);
});
