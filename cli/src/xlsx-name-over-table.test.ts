// A workbook name may read a table, Lengths for Boats[Length], or all its data. A formula over such a name is worked
// out like one that names the table itself, and again when a figure of the table changes, never stored as #NAME?.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Table Boats in A1:B4 of Slips, the names Lengths over its second column and Fleet over its data; Sums is empty. */
function boats(): string {
  const s = new XSheet("Slips");
  s.line(1, 1, [{ v: "Boat" }, { v: "Length" }]);
  s.line(2, 1, [{ v: "Tern" }, { v: 6 }]);
  s.line(3, 1, [{ v: "Dunlin" }, { v: 9 }]);
  s.line(4, 1, [{ v: "Knot" }, { v: 12.5 }]);
  s.tables.push({ name: "Boats", ref: "A1:B4", totals: false, columns: [{ name: "Boat" }, { name: "Length" }] });
  const sums = new XSheet("Sums");
  sums.put(1, 3, { v: "Summary" });
  const names = [
    { name: "Lengths", formula: "Boats[Length]" },
    { name: "Fleet", formula: "Boats[]" },
  ];
  return written("Boats.xlsx", writeXlsx({ title: "Boats", sheets: [s, sums], names, date1904: false }));
}

const stored = (file: string): unknown[] => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [1, 2].map((row) => {
    const c = m.model.sheets[1]?.cells.get(row, 1)?.cached;
    return c?.kind === "number" ? c.n : c;
  });
};

async function saved(file: string, path: string, edit: (text: string) => string): Promise<string> {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, edit(readFileSync(at, "utf8")));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

describe("a formula over a name that reads a table", () => {
  it("is worked out when it is written and when a figure of the table changes", async () => {
    const file = boats();
    await runAo(["open", file], NO_RENDERER);
    const text = await saved(file, "sheets/Sums.md", (t) => `${t.trimEnd()}\nA1: =SUM(Lengths)\nA2: =ROWS(Fleet)\n`);
    expect(text).not.toContain("#NAME?");
    expect(stored(file)).toEqual([27.5, 3]);
    await saved(file, "sheets/Slips.md", (t) => t.replace(/(Dunlin.*)\b9\b/u, (_, before: string) => `${before}10`));
    expect(stored(file)).toEqual([28.5, 3]);
  });
});
