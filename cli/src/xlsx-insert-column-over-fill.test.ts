// A new column inserted with a header and a formula fills its cells itself; a cell line of the new column under its
// insert line, a typed value, a formula or another header, is written over what the insert put there, since nothing
// changed under it: the agent's line wins over the insert's own fill, as a new row's does.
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

/** Sheet "Millrace": a kind a row, its bushels, in C twice them; the bushels summed in row 6. */
function millrace(): XSheet {
  const s = new XSheet("Millrace");
  s.line(1, 1, [{ v: "Kind" }, { v: "Bushels" }, { v: "Groats" }]);
  const rows: [string, number][] = [
    ["Emmer", 3],
    ["Einkorn", 1],
    ["Durum", 4],
    ["Kamut", 2],
  ];
  rows.forEach(([kind, n], k) =>
    s.line(k + 2, 1, [{ v: kind }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(6, 1, [{ v: "All" }, { f: "SUM(B2:B5)", v: 10 }]);
  return s;
}

/** Column C of the saved sheet, rows 1 to 5: each cell's value, a formula as stored with its value. */
function columnC(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [1, 2, 3, 4, 5].map((row) => {
    const c = s?.cells.get(row, 3);
    const v = c?.cached;
    const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
    return c?.formula === null || c?.formula === undefined ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

/** The book opened, `lines` put at the end of its sheet file, and saved. */
async function saved(lines: readonly string[]): Promise<{ file: string; text: string }> {
  const file = bookFile("Millrace.xlsx", [millrace()]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "sheets", "Millrace.md");
  const text = readFileSync(path, "utf8");
  writeFileSync(path, `${text.replace(/\n+$/u, "")}\n${lines.join("\n")}\n`);
  return { file, text: (await savedByCommand(file)).text };
}

const INSERT = 'insert 1 column after B · header "Bolted" · formula =B2*3';

describe("a new column's cell line in a column the insert fills", () => {
  it("a typed value is written over the fill", async () => {
    const s = await saved([INSERT, "C3: 9"]);
    expect(s.text).not.toContain("Not written");
    expect(columnC(s.file)).toEqual(["Bolted", "=B2*3 → 9", "9", "=B4*3 → 12", "=B5*3 → 6"]);
  });

  it("a formula is written over the fill", async () => {
    const s = await saved([INSERT, "C4: =B4*5"]);
    expect(s.text).not.toContain("Not written");
    expect(columnC(s.file)[3]).toBe("=B4*5 → 20");
  });

  it("another header is written over the insert's", async () => {
    const s = await saved([INSERT, "C1: Sieved"]);
    expect(s.text).not.toContain("Not written");
    expect(columnC(s.file)[0]).toBe("Sieved");
  });
});
