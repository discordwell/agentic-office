// Rows put into a list with a running total, =C3+B4 down column C, leave it one running total: each new row's reads the
// row above it, and the row under them reads the last new one, where it read on past them and every total below was
// short, unsaid. So wherever the rows go in, several at once, and in a column a file holds as one shared formula; the
// receipt names each cell of the file that was set to go on.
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

/** The book opened, its sheet's file changed by `edit`, saved: the receipt, and column C from row 3 down. */
async function saved(bytes: Uint8Array, edit: (text: string) => string): Promise<{ text: string; column: string[] }> {
  const file = written("Osiers.xlsx", bytes);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Osiers.md");
  const was = readFileSync(path, "utf8");
  const now = edit(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const said = await runAo(["save", file], NO_RENDERER);
  expect(said.exit, said.text).toBe(0);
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

/** Column C of a running total of these loads. */
const running = (...loads: number[]): string[] =>
  upTo(loads).map((n, k) => `=${k === 0 ? "B3" : `C${k + 2}+B${k + 3}`} ${n}`);

describe("rows put into a list with a running total", () => {
  it.each([
    ["under its first row", 3, [30, 5, 12, 45, 8, 21], "Osiers!C5 goes on from the row above it, =C4+B5, as its column does"],
    ["in its middle", 5, [30, 12, 45, 5, 8, 21], "Osiers!C7 goes on from the row above it, =C6+B7, as its column does"],
    ["above its last", 6, [30, 12, 45, 8, 5, 21], "Osiers!C8 goes on from the row above it, =C7+B8, as its column does"],
  ])("are counted by it %s", async (_, row, loads, named) => {
    const { text, column } = await saved(osiers(), under(row, 5));
    expect(column).toEqual(running(...loads));
    expect(text).toContain(named);
  });

  it("are counted several at once and in two places", async () => {
    const { column } = await saved(osiers(), (t) => under(6, 7)(under(3, 5, 6)(t)));
    expect(column).toEqual(running(30, 5, 6, 12, 45, 8, 7, 21));
  });

  it("are counted where the column is one shared formula", async () => {
    const { column } = await saved(shared(), under(4, 5));
    expect(column).toEqual(running(30, 12, 5, 45, 8, 21));
  });

  it("leave a row that holds another formula as it was", async () => {
    const { column } = await saved(osiers("C4+B6"), under(5, 5));
    expect(column.map((c) => c.split(" ")[0])).toEqual(["=B3", "=C3+B4", "=C4+B5", "=C5+B6", "=C4+B7", "=C7+B8"]);
  });
});
