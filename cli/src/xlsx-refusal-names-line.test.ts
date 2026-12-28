// A line refused for a reason the engine gives without its cell, a formula naming a sheet the book lacks, is named by
// that formula: it is refused with its true reason on the first save, and the other lines of its call are written, a
// look the same save gives those cells too. Nothing but the save writes the book while it saves, so no refusal says
// the workbook changed under a line. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");
const formatPath = (file: string): string => join(`${file}.ao`, "format.md");

/** Two metals and their counts, saved and opened anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Metals.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), "A1: Metal counts\nA3: pewter\nB3: 14\nA4: solder\nB4: 9\n");
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Each of `cells` of the saved sheet: its formula or value, then its number format. */
function saved(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    const code = c === undefined ? "General" : (m.model.styles.classOf(c.xf)?.numberFormat.code ?? "General");
    return `${c?.formula == null ? shown : `=${c.formula.stored}`} [${code}]`;
  });
}

/** C3 reads a sheet the book lacks and C4 is a plain number; with `look`, both get a number format too. */
async function save(file: string, look: boolean): Promise<string> {
  writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}C3: =Vault!A1\nC4: 5\n`);
  if (look) writeFileSync(formatPath(file), `${readFileSync(formatPath(file), "utf8")}C3:C4: number #,##0.0\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

describe("a formula naming a sheet the book lacks", () => {
  it("is refused for that on the first save, while the number beside it and their look are written", async () => {
    const file = await book();
    const text = await save(file, true);
    expect(text).not.toMatch(/changed under this line/u);
    expect(text).toMatch(/line \d+: C3 \(empty\) → =Vault!A1: not written, since no sheet Vault; the sheets are Sheet1/u);
    expect(text).not.toMatch(/C4 \(empty\) → 5: not written/u);
    expect(saved(file, ["C3", "C4"])).toEqual([" [#,##0.0]", "5 [#,##0.0]"]);
  });

  it("leaves the lines beside a refused call written when the save gives their cells a look", async () => {
    const file = await book();
    const lines = "C3: =SEQUENCE(2)\nC4: 5\nD3: =NOSUCHFN(1)\nD4: 6\n";
    writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}${lines}`);
    writeFileSync(formatPath(file), `${readFileSync(formatPath(file), "utf8")}C3:D4: number #,##0.0\n`);
    const text = (await runAo(["save", file], NO_RENDERER)).text;
    expect(text).not.toMatch(/changed under this line|an earlier write of this save/u);
    expect(text).toMatch(/C3 \(empty\) → =SEQUENCE\(2\): not written, since its answer fills several cells/u);
    expect(text).toMatch(/D3 \(empty\) → =NOSUCHFN\(1\): not written, since Excel has no function NOSUCHFN/u);
    expect(saved(file, ["C3", "C4", "D3", "D4"])).toEqual([
      " [#,##0.0]",
      "5 [#,##0.0]",
      " [#,##0.0]",
      "6 [#,##0.0]",
    ]);
  });

  it("leaves the number beside it written in a save with no look", async () => {
    const file = await book();
    const text = await save(file, false);
    expect(text).toMatch(/C3 \(empty\) → =Vault!A1: not written, since no sheet Vault/u);
    expect(text).not.toMatch(/C4 \(empty\) → 5: not written/u);
    expect(saved(file, ["C3", "C4"])).toEqual([" [General]", "5 [General]"]);
  });
});
