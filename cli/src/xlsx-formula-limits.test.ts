// A formula of very many parts, typed or in the file already, beside other lines: the save writes the others and, of
// the formula, all that Excel takes, left for Excel to work out. One past a limit of Excel's, which opens no file that
// holds it, is not written, and the receipt says which limit.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const times = (n: number, part: string, by: string): string => Array.from({ length: n }, () => part).join(by);

/** The receipt and the sheet laid out again, once `lines` are saved in a book whose C2 holds `held`. */
async function saved(lines: string, held: string | null = null): Promise<{ exit: number; text: string; sheet: string }> {
  const s = new XSheet("Kiln");
  s.line(1, 1, [{ v: "Batch" }, { v: "Tiles" }, { v: "Fired" }, { v: "Twice" }]);
  s.line(2, 1, [{ v: "north" }, { v: 3 }, held === null ? { v: 1 } : { f: held, v: "x" }, { f: "B2*2", v: 6 }]);
  ["south", "west"].forEach((n, k) => s.line(k + 3, 1, [{ v: n }, { v: 7 }, { v: 1 }, { f: `B${k + 3}*2`, v: 14 }]));
  const file = bookFile("Kiln.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Kiln.md");
  writeFileSync(path, `${readFileSync(path, "utf8").replace("| 3 |", "| 5 |")}${lines}`);
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, text: r.text, sheet: readFileSync(path, "utf8") };
}

it.each([
  ["plus signs", times(2_000, "B2", "+")],
  ["brackets", `${"(".repeat(2_000)}B2${")".repeat(2_000)}`],
  ["minus signs", `${"-".repeat(2_000)}B2`],
])("a formula of 2,000 %s is written for Excel to work out, and the save's other lines with it", async (_, f) => {
  const r = await saved(`F2: =${f}\n`);
  expect(r.exit, r.text.slice(0, 500)).toBe(0);
  expect(r.sheet).toContain("→ 10");
  expect(r.text).toMatch(/F2: .*too many parts one inside the other/u);
});

it("a text longer than a cell takes is not written, nor a new row that holds one, and the save's other lines are", async () => {
  const long = "clay ".repeat(6_554);
  const r = await saved(`+ | ${long} | 4 | 1 | →\nF2: ${long}\nF3: ${long.slice(0, 32_767)}\n`);
  expect(r.exit).toBe(1);
  expect(r.text.match(/the text has 32,7\d\d characters, and a cell takes 32,767/gu)).toHaveLength(2);
  expect(r.sheet).toContain("→ 10");
  expect(r.sheet).toContain(`| ${long.slice(0, 32_767)}`);
  expect(r.sheet).toContain(`+ | ${long}`);
});

it("a file that holds a formula of 2,000 parts is saved", async () => {
  const r = await saved("", times(2_000, "B2", "&"));
  expect(r.exit, r.text.slice(0, 500)).toBe(0);
  expect(r.sheet).toContain("→ 10");
});

it.each([
  [times(3_000, "B2", "+"), /longer than the 8,192 characters/u],
  [`${"IF(B2>9,1,".repeat(70)}0${")".repeat(70)}`, /more than the 64 deep/u],
  [`SUM(${times(300, "B2", ",")})`, /more than the 255 arguments/u],
  [`B2&"${"clay ".repeat(60)}"`, /a text in quotes longer than the 255 characters/u],
])("a formula past a limit of Excel's is not written, and the save's other lines are", async (f, why) => {
  const r = await saved(`F2: =${f}\n`);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(why);
  expect(r.sheet).toContain("→ 10");
});
