// A block of settings over a working table, the empty row between them filled with one more setting: the table under
// its title and header stays a table of its own. A settings row of a label and dates was read as the header of every
// row down to the table's foot, and the new row was told it left a column empty that every other row fills.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const DATE = { numFmt: "yyyy-mm-dd" };
const SHOPS = ["Quillfen", "Dunlish", "Oxmere"];
const SEEDS = ["Turnip", "Swede", "Salsify", "Skirret", "Orache", "Purslane", "Cress", "Mizuna"];

/**
 * Sheet "Sowing": settings in rows 3 to 9, two of them dated, then an empty row 10, a title in row 11, the shops over
 * their columns in row 12, a header in row 13, a seed a row under it and a total row.
 */
function sowing(): XSheet {
  const s = new XSheet("Sowing");
  s.put(1, 1, { v: "Seed costs" });
  s.put(3, 1, { v: "Settings" });
  s.line(4, 1, [{ v: "Sowings a year" }, { v: 4 }]);
  s.line(5, 2, SHOPS.map((v) => ({ v })));
  s.line(6, 1, [{ v: "Postage per parcel" }, { v: 2.1 }, { v: 3.4 }, { v: 1.75 }]);
  s.line(7, 1, [{ v: "Free postage over" }, { v: 40 }, { v: 25 }, { v: "No free postage" }]);
  s.line(8, 1, [{ v: "Price list dated" }, { v: 47208, s: DATE }, { v: 47215, s: DATE }]);
  s.put(8, 4, { v: "Not dated" });
  s.line(9, 1, [{ v: "Prices held until" }, { v: 47300, s: DATE }, { v: "Not stated" }]);
  s.put(9, 4, { v: 47177, s: DATE });
  s.put(11, 1, { v: "Working" });
  for (const [k, shop] of SHOPS.entries()) s.put(12, 4 + 3 * k, { v: shop });
  const per = ["Per pack", "Packs", "Cost"];
  s.line(13, 1, ["Seed", "Unit", "Used", ...per, ...per, ...per].map((v) => ({ v })));
  for (const [k, seed] of SEEDS.entries()) {
    const r = 14 + k;
    const shops = [0, 1, 2].flatMap((j): XCell[] => [{ v: 2 + j }, { v: k + 1 }, { v: (k + 1) * 2 }]);
    s.line(r, 1, [{ v: seed }, { v: "packets" }, { v: 10 + k }, ...shops]);
  }
  const foot = 14 + SEEDS.length;
  s.put(foot, 1, { v: "Total" });
  for (const col of [6, 9, 12]) {
    const letter = String.fromCharCode(64 + col);
    s.put(foot, col, { f: `SUM(${letter}14:${letter}${foot - 1})`, v: 72 });
  }
  return s;
}

describe("a settings block over a table, the empty row between them filled", () => {
  it("leaves the table its own header, and names no column the new row leaves empty", async () => {
    const file = bookFile("Sowing.xlsx", [sowing()]);
    await runAo(["open", file], COMMAND_ENV);
    const path = join(`${file}.ao`, "sheets", "Sowing.md");
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^A11: Working$/mu);
    const table = /^## A13:L22: .*header row 13$/mu;
    expect(text).toMatch(table);
    writeFileSync(path, text.replace(/^A11: Working$/mu, "A10: Bulk discount\nB10: 5%\n$&"));
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Left empty in a row this save wrote");
    const after = readFileSync(path, "utf8");
    expect(after).not.toMatch(/^## A8:/mu);
    expect(after).toMatch(table);
  });
});
