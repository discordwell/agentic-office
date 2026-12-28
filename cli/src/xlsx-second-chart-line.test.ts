// A chart has one line in charts.md. A chart's line copied to add a chart like it, its number left on it, is a second
// line for that chart: it is not written over the chart, and the folder keeps it beside the first until it is fixed.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const save = (file: string) => runAo(["save", file], NO_RENDERER);
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");
const lines = (file: string): string[] => readFileSync(chartsPath(file), "utf8").split("\n").filter((l) => l.startsWith("chart"));
const change = (file: string, to: (text: string) => string): void =>
  writeFileSync(chartsPath(file), to(readFileSync(chartsPath(file), "utf8")));

/** The titles of the saved file's charts. */
function titles(file: string): (string | null)[] {
  const read = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof read === "string") throw new Error(read);
  return read.model.sheets.flatMap((s) => s.charts.map((c) => c.title));
}

/** A saved workbook with a list of skiffs and a chart of their oars. */
async function charted(): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Skiffs.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "1 | Skiff | Oars\n2 | Beech | 4\n3 | Cedar | 6\n4 | Hazel | 8\n");
  writeFileSync(chartsPath(file), '## Sheet1\nchart: bar "Oars" · at D2:J16 · categories A2:A4 · series B2:B4 named B1\n');
  const r = await save(file);
  expect(r.exit, r.text).toBe(0);
  return file;
}

it("does not write a second line for a chart over it, in that save or the next", async () => {
  for (const first of ["Oars", "Kelp"]) {
    const file = await charted();
    const [own = ""] = lines(file);
    const copy = own.replace('"Oars"', '"Neap"').replace("D2:J16", "D20:J34");
    change(file, (t) => `${t.replace('bar "Oars"', `bar "${first}"`)}${copy}\n`);
    const r = await save(file);
    expect(r.exit, r.text).toBe(1);
    expect(r.text).toMatch(/line \d+ is chart 1's already, and a chart has one line: change that one, or write `chart:` for `chart 1:`/u);
    expect(titles(file)).toEqual([first]);
    expect(lines(file)).toEqual([own.replace('"Oars"', `"${first}"`), copy]);
    expect((await save(file)).exit).toBe(1);
    expect(titles(file)).toEqual([first]);
    // The number taken off, the copy is a chart of its own.
    change(file, (t) => t.replace(copy, copy.replace("chart 1:", "chart:")));
    const fixed = await save(file);
    expect(fixed.exit, fixed.text).toBe(0);
    expect(titles(file)).toEqual([first, "Neap"]);
  }
});
