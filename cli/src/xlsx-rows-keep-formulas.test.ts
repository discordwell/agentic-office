// A sheet with two blocks, where each row of the lower one adds its own figure to one of the upper: =B2+B7 in D7, =B3+B8
// in D8, =B4+B9 in D9. A row or a column put in or taken out leaves every other row the formula it had, each reference
// at the cell it named: what stands above the new row stays, and what stands below goes along. It holds where the file
// writes each formula out and where one is shared down the column or across the row. The new row takes the formula of the
// row beside it, as that row holds it then.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Berths": what each of three boats owed (rows 2 to 4), and below what each took on since, with both together. */
function berths(): Uint8Array {
  const s = new XSheet("Berths");
  s.line(1, 1, [{ v: "Owed" }, { v: "Dues" }, { v: "Hire" }]);
  [["Tern", 100, 1000], ["Heron", 200, 2000], ["Teal", 300, 3000]].forEach((cells, k) => s.line(k + 2, 1, cells.map((v) => ({ v }))));
  s.line(6, 1, [{ v: "Since" }, { v: "Dues" }, { v: "Hire" }, { v: "Dues in all" }, { v: "Hire in all" }]);
  [["Tern", 1, 10], ["Heron", 2, 20], ["Teal", 3, 30]].forEach((cells, k) => {
    const r = k + 7;
    const own = [100, 1000].map((n, at) => ({ f: `${"BC"[at]}${r - 5}+${"BC"[at]}${r}`, v: (k + 1) * n + Number(cells[at + 1]) }));
    s.line(r, 1, [...cells.map((v) => ({ v })), ...own]);
  });
  return writeXlsx({ title: "Berths", sheets: [s], names: [], date1904: false });
}

/** The same with its formulas shared `down` each column or `across` each row, as a program writes one filled that way. */
function shared(way: "down" | "across"): Uint8Array {
  const opened = openPackage(berths(), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const part = "/xl/worksheets/sheet1.xml" as PartName;
  const xml = partXml(opened.doc, part);
  if (xml?.ok !== true) throw new Error("no sheet");
  const cells = [7, 8, 9].flatMap((r) => ["B", "C"].map((col, at) => ({ r, col, at, f: `<f>${col}${r - 5}+${col}${r}</f>` })));
  const text = cells.reduce((t, { r, col, at, f }) => {
    if (!t.includes(f)) throw new Error(`no ${f}`);
    const [first, si, ref] = way === "down" ? [r === 7, at, `${"DE"[at]}7:${"DE"[at]}9`] : [at === 0, r - 7, `D${r}:E${r}`];
    return t.replace(f, first ? `<f t="shared" ref="${ref}" si="${si}">${col}${r - 5}+${col}${r}</f>` : `<f t="shared" si="${si}"/>`);
  }, xml.xml.text);
  const edited = replaceParts(opened.doc, [{ part, text }]);
  if (!edited.ok) throw new Error(edited.refusal.detail);
  return savePackage(edited.doc);
}

/** The book opened, its sheet's file changed by `edit`, saved: each formula with its value, by its cell. */
async function saved(bytes: Uint8Array, edit: (text: string) => string): Promise<Record<string, string>> {
  const file = written("Berths.xlsx", bytes);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Berths.md");
  const was = readFileSync(path, "utf8");
  const now = edit(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const said = await runAo(["save", file], NO_RENDERER);
  expect(said.exit, said.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const out: Record<string, string> = {};
  for (let row = 1; row <= 12; row++)
    for (let col = 1; col <= 7; col++) {
      const c = m.model.sheets[0]?.cells.get(row, col);
      if (c?.formula != null) out[`${"ABCDEFG"[col - 1]}${row}`] = `=${c.formula.stored} ${c.cached?.kind === "number" ? c.cached.n : c.cached?.kind}`;
    }
  return out;
}

const line = (row: number): RegExp => new RegExp(`^${row} \\| .*\\n`, "mu");
const under = (row: number, words: string) => (text: string): string => text.replace(line(row), (l) => `${l}+ | ${words}\n`);

describe.each([
  ["written out", berths],
  ["shared down the column", () => shared("down")],
  ["shared across the row", () => shared("across")],
])("the formulas of rows nobody touched, %s", (_, book) => {
  it("stay at the cells they named when a row is put in between them", async () => {
    expect(await saved(book(), under(7, "Wren | 50 | 500"))).toEqual({
      D7: "=B2+B7 101", E7: "=C2+C7 1010",
      D8: "=B2+B8 150", E8: "=C2+C8 1500",
      D9: "=B3+B9 202", E9: "=C3+C9 2020",
      D10: "=B4+B10 303", E10: "=C4+C10 3030",
    });
  });

  it("stay at them when a row is put into the block above", async () => {
    expect(await saved(book(), under(2, "Wren | 50 | 500"))).toEqual({
      D8: "=B2+B8 101", E8: "=C2+C8 1010",
      D9: "=B4+B9 202", E9: "=C4+C9 2020",
      D10: "=B5+B10 303", E10: "=C5+C10 3030",
    });
  });

  it("stay at them when a row is taken out", async () => {
    expect(await saved(book(), (text) => text.replace(line(8), ""))).toEqual({
      D7: "=B2+B7 101", E7: "=C2+C7 1010",
      D8: "=B4+B8 303", E8: "=C4+C8 3030",
    });
  });
});
