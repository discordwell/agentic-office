// Formulas that read a table's columns and were in the file before there was a table of that name, as another program or
// an earlier save can leave them: the save that makes the table works them out, with what reads them, and stores their
// values. Until then the receipt says that there is no table of that name yet, and how one is made.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet Crates: Fruit and Weight, 12, 7 and 21 in rows 2 to 4; Sums reads Crop[Weight] and Plums[Weight], no value stored. */
function crates(): string {
  const s = new XSheet("Crates");
  s.line(1, 1, [{ v: "Fruit" }, { v: "Weight" }]);
  [["Pears", 12], ["Quinces", 7], ["Medlars", 21]].forEach(([fruit, kg], k) => s.line(k + 2, 1, [{ v: fruit ?? "" }, { v: kg ?? 0 }]));
  const sums = new XSheet("Sums");
  sums.put(1, 1, { f: "SUM(Crop[Weight])" });
  sums.put(2, 1, { f: "A1*2" });
  sums.put(3, 1, { f: "SUM(Plums[Weight])" });
  return bookFile("Crates.xlsx", [s, sums]);
}

/** What Sums!A1 to A3 hold: a number, or "none". */
function sums(file: string): (number | string)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [1, 2, 3].map((row) => {
    const c = m.model.sheets[1]?.cells.get(row, 1)?.cached;
    return c?.kind === "number" ? c.n : "none";
  });
}

const edit = (file: string, path: string, change: (text: string) => string): void => {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, change(readFileSync(at, "utf8")));
};
const save = async (file: string): Promise<string> => (await runAo(["save", file], NO_RENDERER)).text;

describe("formulas that read a table the file does not have yet", () => {
  it("are worked out by the save that makes the table", async () => {
    const file = crates();
    await runAo(["open", file], NO_RENDERER);
    edit(file, "format.md", (t) => t.replace(/^## Crates$/mu, "## Crates\nA1:B4: table Crop"));
    const text = await save(file);
    expect(sums(file)).toEqual([40, 80, "none"]);
    expect(text).toContain("no value in Sums!A3: the workbook has no table Plums yet: `table Plums` on the look line of its range in format.md makes it");
    expect(text).toContain("its value stored in the file; Sums!A3 holds none yet, as before.");
    expect(readFileSync(join(`${file}.ao`, "sheets/Sums.md"), "utf8")).toContain("A1: =SUM(Crop[Weight]) → 40");
  });

  it("are named with the table they lack by a save that makes none", async () => {
    const file = crates();
    await runAo(["open", file], NO_RENDERER);
    edit(file, "sheets/Crates.md", (t) => t.replace("Pears", "Apples"));
    const text = await save(file);
    expect(sums(file)).toEqual(["none", "none", "none"]);
    expect(text).toContain("no value in Sums!A1: the workbook has no table Crop yet: `table Crop` on the look line");
    expect(text).not.toMatch(/left for Excel to work out when it opens the file: Sums!A[13]/u);
  });

  it("are refused as typed with the line that makes the table", async () => {
    const file = crates();
    await runAo(["open", file], NO_RENDERER);
    appendFileSync(join(`${file}.ao`, "sheets/Sums.md"), "B1: =MAX(Figs[Weight])\n");
    expect(await save(file)).toContain(
      "=MAX(Figs[Weight]): not written, since the workbook has no table or name Figs yet: `table Figs` on the look line of its range in format.md makes one, in the same save too",
    );
  });
});
