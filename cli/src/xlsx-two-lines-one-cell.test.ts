// Two lines of a sheet file that write one cell: the cell takes the later line's value, and the receipt says which it
// took, under an insert's lines (`B4:B5: 2` and then `B5: 1`, both the new rows') as in the sheet's own cells. Two
// formula ranges that meet are not both written: the later is named not written, with the line it meets. Each save
// runs as the command line runs it, so a save that never ends fails here at the limit; values are read from the file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Quern": a hopper a row with its grist, and in C twice that, rows 2 to 6. */
function quern(): XSheet {
  const s = new XSheet("Quern");
  s.line(1, 1, ["Hopper", "Grist", "Milled"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["Flume", 3],
    ["Dyke", 2],
    ["Leat", 1],
    ["Sump", 4],
    ["Sieve", 2],
  ];
  rows.forEach(([name, n], k) => {
    s.line(k + 2, 1, [{ v: name }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]);
  });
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

/** The book opened and its sheet file edited by `edit`; the file, and the line number of each edited line. */
async function edited(edit: (text: string) => string): Promise<[string, (line: string) => number]> {
  const file = bookFile("Quern.xlsx", [quern()]);
  await runAo(["open", file], COMMAND_ENV);
  const sheet = join(`${file}.ao`, "sheets", "Quern.md");
  const text = edit(readFileSync(sheet, "utf8"));
  writeFileSync(sheet, text);
  return [file, (line) => text.split("\n").indexOf(line) + 1];
}

/** The sheet file with `lines` put after its last line. */
const appended =
  (...lines: string[]) =>
  (text: string): string =>
    `${text.replace(/\n+$/u, "")}\n${lines.join("\n")}\n`;

describe("two lines that write one cell", () => {
  it("under an insert's lines, give the new row's cell the later line's value", async () => {
    const dyke = "3 | Dyke | 2 | → 4";
    const run = [dyke, "insert 2 rows after 3", "A4: Riddle", "A5: Tuns", "B4:B5: 2", "B5: 1"];
    const [file, n] = await edited((text) => {
      expect(text).toContain(`\n${dyke}\n`);
      return text.replace(`\n${dyke}\n`, `\n${run.join("\n")}\n`);
    });
    const saved = await savedByCommand(file);
    expect(saved.text).toContain(`line ${n("B5: 1")}: B5 (new row) → 1`);
    const why = `B5 (new row) takes line ${n("B5: 1")}'s 1, written over line ${n("B4:B5: 2")}'s 2`;
    expect(saved.text).toContain(why);
    expect(saved.exit).toBe(0);
    const at = (...xs: string[]): (string | undefined)[] => xs.map((x) => cellsOf(file)[x]);
    expect({ new: at("A4", "B4", "C4", "A5", "B5", "C5"), on: at("A6", "B6") }).toEqual({
      new: ["Riddle", "2", "=B4*2 → 4", "Tuns", "1", "=B5*2 → 2"],
      on: ["Leat", "1"],
    });
    expect((await savedByCommand(file)).text).toContain("Nothing to save");
  });

  it("in the sheet's own cells, give the cell the later line's, a range or a cell", async () => {
    const lines = ["E2:E3: 5", "E3: 1", "F2: 1", "F2:F3: 5"];
    const [file, n] = await edited(appended(...lines));
    const saved = await savedByCommand(file);
    const e3 = `E3 takes line ${n("E3: 1")}'s 1, written over line ${n("E2:E3: 5")}'s 5`;
    const f2 = `F2 takes line ${n("F2:F3: 5")}'s 5, written over line ${n("F2: 1")}'s 1`;
    expect(saved.text).toContain(e3);
    expect(saved.text).toContain(f2);
    expect(saved.exit).toBe(0);
    const cells = cellsOf(file);
    expect(["E2", "E3", "F2", "F3"].map((x) => cells[x])).toEqual(["5", "1", "5", "5"]);
  });

  it("as two formula ranges that meet, write the first and name the later", async () => {
    const [file, n] = await edited(appended("E2:E4: =B2*3", "E3:E5: =B3*4"));
    const saved = await savedByCommand(file);
    const why = `since line ${n("E2:E4: =B2*3")} writes E3:E4 too; give each cell one line`;
    const line = `line ${n("E3:E5: =B3*4")}: E3:E5 filled with =B3*4: not written`;
    expect(saved.text).toContain(`${line}, ${why}`);
    expect(saved.exit).toBe(1);
    const cells = cellsOf(file);
    expect(["E2", "E3", "E4", "E5"].map((x) => cells[x])).toEqual([
      "=B2*3 → 9",
      "=B3*3 → 6",
      "=B4*3 → 3",
      undefined,
    ]);
  });
});
