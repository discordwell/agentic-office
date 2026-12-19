// A range line's formula over its cells is what the line asked for: the receipt does not name those cells "unlike the
// rest of their column", whatever rows the same save inserts or deletes around them. A one-cell line whose formula
// is unlike its column's is still named, as a slip a reader would want to see.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Rills": six rills, water in and pooled, and in D their difference, a word in row 4. */
function rills(): Uint8Array {
  const s = new XSheet("Rills");
  s.line(1, 1, [{ v: "Rill" }, { v: "Inflow" }, { v: "Pooled" }, { v: "Shed" }]);
  const rows: [string, number, number][] = [
    ["ghyll", 9.25, 2],
    ["runnel", 8.74, 3],
    ["gully", 5, 1],
    ["freshet", 7, 2],
    ["soak", 6, 4],
    ["sump", 4, 1.5],
  ];
  rows.forEach(([rill, a, b], k) => {
    const r = k + 2;
    const d = r === 4 ? { v: "silted" } : { f: `B${String(r)}-C${String(r)}`, v: a - b };
    s.line(r, 1, [{ v: rill }, { v: a }, { v: b }, d]);
  });
  return writeXlsx({ title: "Rills", sheets: [s], names: [], date1904: false });
}

/** The receipt's "unlike the rest of their column" line once `edit` has changed the sheet file; "" for none. */
async function unlike(edit: (text: string) => string): Promise<string> {
  const file = written("Rills.xlsx", rills());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Rills.md");
  writeFileSync(sheet, edit(readFileSync(sheet, "utf8")));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return /^- unlike the rest of their column now.*$/mu.exec(saved.text)?.[0] ?? "";
}

const ROUND = (t: string): string => {
  expect(t).toContain("\nD2:D3: =B2-C2\n");
  return t.replace("\nD2:D3: =B2-C2\n", "\nD2:D3: =ROUND(B2-C2,1)\n");
};

it("leaves a range line's cells unnamed, alone and beside a row under a deleted row", async () => {
  const alone = await unlike(ROUND);
  const insert = "\ninsert 1 row after 2\nA3: dribble\nB3: 3.27\nC3: 1\n";
  const moved = await unlike((t) => ROUND(t).replace(/\n2 \| ghyll \| [^\n]*\n/u, insert));
  const one = await unlike((t) => `${t.trimEnd()}\nD6: =ROUND(B6-C6,1)\n`);
  expect({ alone, moved, one: /Rills!D6 holds =ROUND\(B6-C6,1\)/u.test(one) }).toEqual({
    alone: "",
    moved: "",
    one: true,
  });
});
