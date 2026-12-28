// A row inserted after a row the same save deletes, by removing its row line or by a delete line: the new row takes
// the deleted row's place, with every cell its lines write, so the block keeps no empty row, and the receipt names each.
// A new row's cell in a column the save deletes is named not written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Coaming": a spar a row, fore and aft, and in D one formula, fore less aft. */
function coaming(): XSheet {
  const s = new XSheet("Coaming");
  s.line(1, 1, [{ v: "Spar" }, { v: "Fore" }, { v: "Aft" }, { v: "Batten" }]);
  const rows: [string, number, number][] = [
    ["Kedge", 9.25, 2],
    ["Davit", 8.75, 3],
    ["Cleat", 5.25, 1],
    ["Tiller", 4.25, 1.5],
  ];
  rows.forEach(([name, fore, aft], k) => {
    const r = k + 2;
    s.line(r, 1, [{ v: name }, { v: fore }, { v: aft }, { f: `B${r}-C${r}`, v: fore - aft }]);
  });
  return s;
}

/** Each row of the saved sheet: its cells' values, a formula as stored with its value. */
function rowsOf(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return (s?.cells.rowNumbers() ?? []).map((row) =>
    [...(s?.cells.row(row) ?? [])]
      .map((c) => {
        const v = c.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
      })
      .join(" | "),
  );
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Coaming.md");
const KEDGE = "2 | Kedge | 9.25 | 2 | → 7.25";
const NEW_ROW = ["insert 1 row after 2", "A3: Gunwale", "B3: 3.25", "C3: 1"];

/** The book opened, the new row's lines under Kedge's row line, and `edit` made after. */
async function opened(edit: (lines: string[]) => string[]): Promise<string> {
  const file = bookFile("Coaming.xlsx", [coaming()]);
  await runAo(["open", file], NO_RENDERER);
  const lines = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  expect(lines).toContain(KEDGE);
  const added = lines.flatMap((l) => (l === KEDGE ? [l, ...NEW_ROW] : [l]));
  writeFileSync(sheetOf(file), `${edit(added).join("\n")}\n`);
  return file;
}

const SAVED = [
  "Spar | Fore | Aft | Batten",
  "Gunwale | 3.25 | 1 | =B2-C2 → 2.25",
  "Davit | 8.75 | 3 | =B3-C3 → 5.75",
  "Cleat | 5.25 | 1 | =B4-C4 → 4.25",
  "Tiller | 4.25 | 1.5 | =B5-C5 → 2.75",
];

describe("a row inserted after a row the same save deletes", () => {
  for (const [form, edit] of [
    ["its row line removed", (ls: string[]) => ls.filter((l) => l !== KEDGE)],
    ["a delete line", (ls: string[]) => [...ls, "delete row 2"]],
  ] as const)
    it(`by ${form}: takes the deleted row's place with every cell its lines write`, async () => {
      const file = await opened(edit);
      const saved = await runAo(["save", file], NO_RENDERER);
      expect(saved.exit).toBe(0);
      expect(rowsOf(file)).toEqual(SAVED);
      for (const said of ["A3 (new row) → Gunwale", "B3 (new row) → 3.25", "C3 (new row) → 1"])
        expect(saved.text).toContain(said);
      expect((await runAo(["save", file], NO_RENDERER)).text).toContain("Nothing to save");
      const copy = copied(file, "fresh.xlsx");
      await runAo(["open", copy], NO_RENDERER);
      expect(readFileSync(sheetOf(copy), "utf8")).toBe(readFileSync(sheetOf(file), "utf8"));
    });
});

describe("a new row's cell in a column the same save deletes", () => {
  it("is named not written, with what to write instead", async () => {
    const file = await opened((ls) => [...ls, "delete column A"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toContain(
      "A3 (new row) → Gunwale: not written, since column A is one this save deletes; keep column A, or write the cell in a column the save keeps.",
    );
  });
});
