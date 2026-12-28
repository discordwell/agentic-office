// Rows put into a list with a running total, =C3+B4 down column C: each new row's reads the row above it, and a row the
// file had keeps its formula as Excel moves it. So the one under the new rows reads past them, and what they hold is in
// no total below; the receipt names it, with the formula that goes on from there. So wherever the rows go in, several
// at once, and in a column a file holds as one shared formula.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LOADS = [30, 12, 45, 8, 21];
const upTo = (loads: readonly number[]): number[] => loads.map((_, k) => loads.slice(0, k + 1).reduce((a, b) => a + b, 0));

/** Sheet "Osiers": five loads in rows 3 to 7 under the header in row 2, each with the loads so far in column C; `own`, a
 * formula of its own in row 6. */
function osiers(own?: string): Uint8Array {
  const s = new XSheet("Osiers");
  s.line(1, 1, [{ v: "Osiers carried" }]);
  s.line(2, 1, [{ v: "Load" }, { v: "Hods" }, { v: "So far" }]);
  const sums = upTo(LOADS);
  LOADS.forEach((n, k) => {
    const r = k + 3;
    s.line(r, 1, [{ v: `Load ${"abcde"[k]}` }, { v: n }, r === 6 && own !== undefined ? { f: own, v: 50 } : { f: k === 0 ? "B3" : `C${r - 1}+B${r}`, v: sums[k] ?? 0 }]);
  });
  return writeXlsx({ title: "Osiers", sheets: [s], names: [], date1904: false });
}

/** The same with C4:C7 as one shared formula, as Excel writes a column filled down. */
function shared(): Uint8Array {
  const opened = openPackage(osiers(), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const part = "/xl/worksheets/sheet1.xml" as PartName;
  const xml = partXml(opened.doc, part);
  if (xml?.ok !== true) throw new Error("no sheet");
  const text = [5, 6, 7].reduce(
    (t, r) => t.replace(`<f>C${r - 1}+B${r}</f>`, '<f t="shared" si="0"/>'),
    xml.xml.text.replace("<f>C3+B4</f>", '<f t="shared" ref="C4:C7" si="0">C3+B4</f>'),
  );
  if (text.split('t="shared"').length !== 5) throw new Error("the column is not shared");
  const edited = replaceParts(opened.doc, [{ part, text }]);
  if (!edited.ok) throw new Error(edited.refusal.detail);
  return savePackage(edited.doc);
}

/** The book opened, its sheet's file changed by each edit and saved: the last receipt, and column C from row 3 down. */
async function saved(bytes: Uint8Array, ...edits: readonly ((text: string) => string)[]): Promise<{ text: string; column: string[] }> {
  const file = written("Osiers.xlsx", bytes);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Osiers.md");
  let said = { exit: 1, text: "nothing saved" };
  for (const edit of edits) {
    const was = readFileSync(path, "utf8");
    const now = edit(was);
    expect(now).not.toBe(was);
    writeFileSync(path, now);
    said = await runAo(["save", file], NO_RENDERER);
    expect(said.exit, said.text).toBe(0);
  }
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const column: string[] = [];
  for (let row = 3; ; row++) {
    const c = m.model.sheets[0]?.cells.get(row, 3);
    if (c?.formula == null) return { text: said.text, column };
    column.push(`=${c.formula.stored} ${c.cached?.kind === "number" ? String(c.cached.n) : (c.cached?.kind ?? "none")}`);
  }
}

/** New loads under row `row`'s line. */
const under = (row: number, ...loads: number[]) => (text: string): string =>
  text.replace(new RegExp(`^${row} \\| .*$`, "mu"), (line) => [line, ...loads.map((n, k) => `+ | Late ${k + 1} | ${n}`)].join("\n"));

/** Column C of these loads, a `late` one put in: it goes on from the row above, and the others from the one they went on from. */
function kept(...loads: readonly (number | { readonly late: number })[]): string[] {
  const own = { row: 0, sum: 0 };
  const above = { row: 0, sum: 0 };
  return loads.map((load, k) => {
    const row = k + 3;
    const [n, from] = typeof load === "number" ? [load, own] : [load.late, above];
    const sum = from.sum + n;
    const formula = from.row === 0 ? "B3" : `C${from.row}+B${row}`;
    Object.assign(above, { row, sum });
    if (typeof load === "number") Object.assign(own, { row, sum });
    return `=${formula} ${sum}`;
  });
}

describe("rows put into a list with a running total", () => {
  it.each([
    ["under its first row", 3, [30, { late: 5 }, 12, 45, 8, 21], "Osiers!C5 keeps =C3+B5, which reads past what was put in above it; C5: =C4+B5 goes on from there"],
    ["in its middle", 5, [30, 12, 45, { late: 5 }, 8, 21], "Osiers!C7 keeps =C5+B7, which reads past what was put in above it; C7: =C6+B7 goes on from there"],
    ["above its last", 6, [30, 12, 45, 8, { late: 5 }, 21], "Osiers!C8 keeps =C6+B8, which reads past what was put in above it; C8: =C7+B8 goes on from there"],
  ])("go on from the row above, and the row under them is named, %s", async (_, row, loads, named) => {
    const { text, column } = await saved(osiers(), under(row, 5));
    expect(column).toEqual(kept(...loads));
    expect(text).toContain(named);
  });

  it("go on one from the other, in two places at once", async () => {
    const { column } = await saved(osiers(), (t) => under(6, 7)(under(3, 5, 6)(t)));
    expect(column).toEqual(kept(30, { late: 5 }, { late: 6 }, 12, 45, 8, { late: 7 }, 21));
  });

  it("go on where the column is one shared formula", async () => {
    const { column } = await saved(shared(), under(4, 5));
    expect(column).toEqual(kept(30, 12, { late: 5 }, 45, 8, 21));
  });

  it("are counted by every row below once the formula that the receipt names is written", async () => {
    const { column } = await saved(osiers(), under(4, 5), (t) => `${t.trimEnd()}\nC6: =C5+B6\n`);
    expect(column).toEqual(kept(30, 12, 5, 45, 8, 21));
  });

  it("leave a row that holds another formula as it was", async () => {
    const { column } = await saved(osiers("C4+B6"), under(5, 5));
    expect(column.map((c) => c.split(" ")[0])).toEqual(["=B3", "=C3+B4", "=C4+B5", "=C5+B6", "=C4+B7", "=C7+B8"]);
  });
});
