// A column whose header, row cells and formula line are all removed from the folder is emptied, and the receipt says
// so: it does not call the formula line kept while the saved file holds no formula there. A column only partly
// emptied names the cells that keep the formula.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const KILNS = ["firebox", "flue", "damper", "chimney"];
const LOADS = [12, 30, 8, 21];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Four kiln parts and their loads, with `C2:C5: =B2/4` over them; saved, so the folder lays the block out anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Kilnyard.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = KILNS.flatMap((s, k) => [`A${k + 2}: ${s}`, `B${k + 2}: ${LOADS[k] ?? 0}`]);
  const lines = ["A1: Part", "B1: Load", "C1: Quarter", ...rows, "C2:C5: =B2/4"];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(readFileSync(sheetPath(file), "utf8")).toMatch(/^C2:C5: =B2\/4$/mu);
  return file;
}

/** The laid-out sheet file with the C2:C5 line gone and the last cell of each of `rows`' lines removed. */
function dropColumn(file: string, rows: readonly number[]): void {
  const out = readFileSync(sheetPath(file), "utf8")
    .split("\n")
    .filter((l) => !l.startsWith("C2:C5:"))
    .map((l) => {
      const row = Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
      return rows.includes(row) ? l.slice(0, l.lastIndexOf(" | ")) : l;
    });
  writeFileSync(sheetPath(file), out.join("\n"));
}

/** C1:C5 of the saved sheet: each one's formula as stored, else its text, else "". */
function column(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [1, 2, 3, 4, 5].map((row) => {
    const cell = m.model.sheets[0]?.cells.get(row, 3);
    const formula = cell?.formula?.stored;
    if (formula !== undefined) return `=${formula}`;
    return cell?.cached?.kind === "text" ? cell.cached.s : "";
  });
}

describe("a column formula's line removed with the column's cells", () => {
  it("empties the column and says nothing is kept", async () => {
    const file = await book();
    dropColumn(file, [1, 2, 3, 4, 5]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).not.toMatch(/Not written|is kept/u);
    expect(saved.exit).toBe(0);
    expect(column(file)).toEqual(["", "", "", "", ""]);
  });

  it("names the cells that keep the formula when rows still show it", async () => {
    const file = await book();
    dropColumn(file, [2, 3]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      "C2:C5: =B2/4: the line of C2:C5's column formula was removed and is kept in C4, C5, as other lines of the save write the rest",
    );
    expect(column(file)).toEqual(["Quarter", "", "", "=B4/4", "=B5/4"]);
  });
});
