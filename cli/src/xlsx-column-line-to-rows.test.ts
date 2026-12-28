// A column formula's range line removed while every row's line gives its cell a formula of its own: the rows' formulas
// are written and the save says nothing is left unwritten, so `save --close` closes the folder. A row left showing
// `→` keeps the save from calling it all written.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const STONES = ["lintel", "corbel", "finial", "coping"];
const HEFT = [4, 7, 2, 9];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Four stones and their heft, with `C2:C5: =B2*10` over them; saved, so the folder lays the block out anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Stones.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = STONES.flatMap((s, k) => [`A${k + 2}: ${s}`, `B${k + 2}: ${HEFT[k] ?? 0}`]);
  const lines = ["A1: Ashlar", "B1: Heft", "C1: Quoin", ...rows, "C2:C5: =B2*10"];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(readFileSync(sheetPath(file), "utf8")).toMatch(/^C2:C5: =B2\*10$/mu);
  return file;
}

/** The laid-out sheet file with the C2:C5 line gone and each of `rows` given `=B{row}*100` in its line's last cell. */
function ownFormulas(file: string, rows: readonly number[]): void {
  const lines = readFileSync(sheetPath(file), "utf8").split("\n");
  const out = lines
    .filter((l) => !l.startsWith("C2:C5:"))
    .map((l) => {
      const row = Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
      return rows.includes(row) ? `${l.slice(0, l.lastIndexOf(" | "))} | =B${row}*100` : l;
    });
  writeFileSync(sheetPath(file), out.join("\n"));
}

/** C2:C5 of the saved sheet: each one's formula as stored. */
function column(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [2, 3, 4, 5].map((row) => `=${m.model.sheets[0]?.cells.get(row, 3)?.formula?.stored ?? ""}`);
}

describe("a column formula's line removed while its rows give their cells formulas of their own", () => {
  it("writes the rows' formulas, says all is written and closes with --close", async () => {
    const file = await book();
    ownFormulas(file, [2, 3, 4, 5]);
    const saved = await runAo(["save", file, "--close"], NO_RENDERER);
    expect(saved.text).not.toMatch(/Not written|is kept/u);
    expect(saved.exit).toBe(0);
    expect(column(file)).toEqual(["=B2*100", "=B3*100", "=B4*100", "=B5*100"]);
    expect(existsSync(`${file}.ao`)).toBe(false);
  });

  it("names the line not written while a row still shows the line's formula", async () => {
    const file = await book();
    ownFormulas(file, [2, 3]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/C2:C5: =B2\*10: the line of C2:C5's column formula was removed/u);
  });
});
