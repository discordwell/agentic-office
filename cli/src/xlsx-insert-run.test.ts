// The lines right under an `insert` line fill the row it adds until a line names a cell a line before it in that run
// named: a row's line there, changed, that names the new row's cells again is the folder's own line for the row the
// insert moves, so the save ends, writes the new row, and names that line not written with what to write instead.
import { spawn } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const MAIN = join(import.meta.dirname, "main.ts");
const ENV = { PATH: "", AO_LIMIT_S: "30" };

/**
 * `ao save` as the command line runs it: a save in a process of its own, answered by the limit even where it does not
 * end, which then says it goes on in its process; that process is stopped.
 */
async function savedByCommand(file: string): Promise<{ exit: number | null; text: string }> {
  const child = spawn(process.execPath, [MAIN, "save", file], { env: ENV, stdio: "pipe" });
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  const exit = await new Promise<number | null>((done) => child.on("exit", done));
  const going = /goes on in process (\d+)/u.exec(text)?.[1];
  if (going !== undefined) process.kill(Number(going));
  return { exit, text };
}

/** Sheet "Chaff": a sheaf a row, what it threshed, and in C what it gleaned, each row's formula of its own form. */
function chaff(): XSheet {
  const s = new XSheet("Chaff");
  s.line(1, 1, [{ v: "Sheaf" }, { v: "Threshed" }, { v: "Gleaned" }]);
  s.line(2, 1, [{ v: "Teff" }, { v: 10 }, { f: "B2*2", v: 20 }]);
  s.line(3, 1, [{ v: "Emmer" }, { v: 20 }, { f: "B3+5", v: 25 }]);
  s.line(4, 1, [{ v: "Fonio" }, { v: 30 }, { f: "B4-1", v: 29 }]);
  return s;
}

/** Each cell of the saved sheet: a formula as stored with its value, else its value. */
function cellsOf(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const out: Record<string, string> = {};
  const s = m.model.sheets[0];
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const v = c.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      const at = `${String.fromCharCode(64 + c.at.col)}${row}`;
      out[at] = c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
    }
  return out;
}

describe("a changed row line right under an insert's own lines that names the new row's cells", () => {
  it("ends the run: the save ends, writes the new row, and names the line not written", async () => {
    const file = bookFile("Chaff.xlsx", [chaff()]);
    await runAo(["open", file], ENV);
    const sheet = join(`${file}.ao`, "sheets/Chaff.md");
    const text = readFileSync(sheet, "utf8");
    const [teff, emmer] = ["2 | Teff | 10 | =B2*2 → 20", "3 | Emmer | 20 | =B3+5 → 25"];
    expect(text).toContain(`\n${teff}\n${emmer}\n`);
    const under = ["insert 1 row after 2", "A3: Durum", "B3: 7"];
    const changed = "3 | Emmer | 20 | =B3+6";
    const edited = [teff, ...under, changed].join("\n");
    writeFileSync(sheet, text.replace(`\n${teff}\n${emmer}\n`, `\n${edited}\n`));
    const saved = await savedByCommand(file);
    const why = "row 3 is both the row `insert 1 row after 2` adds";
    expect(saved.text).toContain(`line 8: ${changed}: ${why}`);
    expect(saved.exit).toBe(1);
    const cells = cellsOf(file);
    const at = (...xs: string[]): (string | undefined)[] => xs.map((x) => cells[x]);
    const got = {
      teff: at("A2", "B2", "C2"),
      durum: at("A3", "B3"),
      on: at("A4", "B4", "C4", "C5"),
    };
    expect(got).toEqual({
      teff: ["Teff", "10", "=B2*2 → 20"],
      durum: ["Durum", "7"],
      on: ["Emmer", "20", "=B4+5 → 25", "=B5-1 → 29"],
    });
  });
});
