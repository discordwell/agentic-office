// A table a save makes keeps the one formula of a column as Excel does, in its calculatedColumnFormula, so a row added
// to it in Excel fills that column: written as the first data row holds it, whatever that row's own cell holds, and
// again where a later save gives the column another formula. A column of several formulas, or of values, keeps none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Each column of the file's table with its formula for a new row, "Weight =B2*50"; those with none left out. */
function filling(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const table = m.model.sheets[0]?.tables[0];
  return (table?.columns ?? []).flatMap((c) => (c.calculated === null ? [] : [`${c.name} =${c.calculated}`]));
}

async function edited(file: string, path: string, edit: (text: string) => string): Promise<string> {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, edit(readFileSync(at, "utf8")));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

/** Sheet "Store": four crops with their sacks and `weights`, column C, and `under` them, made the table Harvest by a save. */
async function harvest(weights: readonly (string | number)[], under: readonly string[] = []): Promise<string> {
  const s = new XSheet("Store");
  s.line(1, 1, [{ v: "Crop" }, { v: "Sacks" }, { v: "Weight" }]);
  [["Oats", 7], ["Rye", 2], ["Corn", 9], ["Spelt", 4]].forEach(([crop, sacks], k) =>
    s.line(k + 2, 1, [{ v: crop ?? "" }, { v: sacks ?? 0 }]),
  );
  const file = bookFile("Barn.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Store.md");
  const cells = [...weights.map((w, k) => `C${k + 2}: ${w}`), ...under].join("\n");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${cells}\n`);
  await edited(file, "format.md", (t) => `${t.trimEnd()}\nA1:C${under.length === 0 ? 5 : 6}: table Harvest\n`);
  return file;
}

const by = (n: number): string[] => [2, 3, 4, 5].map((r) => `=B${r}*${n}`);

describe("the formula of a column in a table a save makes", () => {
  it("fills a new row, as the first data row holds it", async () => {
    expect(filling(await harvest(by(50)))).toEqual(["Weight =B2*50"]);
  });

  it("stays the column's where one row holds a value of its own, be it the first", async () => {
    expect(filling(await harvest([340, ...by(50).slice(1)]))).toEqual(["Weight =B2*50"]);
  });

  it("is none where the rows hold formulas of several forms, or values", async () => {
    expect(filling(await harvest(["=B2*50", "=B3*45", "=B4*50", "=B5*45"]))).toEqual([]);
    expect(filling(await harvest([350, 100, 450, 200]))).toEqual([]);
  });

  it("is not that of a total in the last row", async () => {
    const file = await harvest(by(50), ["A6: Total", "C6: =SUM(C2:C5)"]);
    expect(filling(file)).toEqual(["Weight =B2*50"]);
  });

  it("follows a later save that gives the column another, not one that changes a row", async () => {
    const file = await harvest(by(50));
    await edited(file, "sheets/Store.md", (t) => t.replace("=B3*50", "=B3*40"));
    expect(filling(file)).toEqual(["Weight =B2*50"]);
    await edited(file, "sheets/Store.md", (t) => t.replaceAll(/=B(\d)\*\d+/gu, "=B$1*60"));
    expect(filling(file)).toEqual(["Weight =B2*60"]);
  });

  it("is changed so in a table with a totals row, which keeps its own", async () => {
    const s = new XSheet("Store");
    s.line(1, 1, [{ v: "Crop" }, { v: "Sacks" }, { v: "Weight" }]);
    [["Oats", 7], ["Rye", 2]].forEach(([crop, sacks], k) =>
      s.line(k + 2, 1, [{ v: crop ?? "" }, { v: sacks ?? 0 }, { f: `B${k + 2}*50`, v: Number(sacks) * 50 }]),
    );
    s.line(4, 1, [{ v: "Total" }, null, { f: "SUBTOTAL(109,Harvest[Weight])", v: 450 }]);
    s.tables.push({
      name: "Harvest",
      ref: "A1:C4",
      totals: true,
      columns: [
        { name: "Crop", totalsLabel: "Total" },
        { name: "Sacks" },
        { name: "Weight", calculated: "B2*50", totalsFunction: "sum" },
      ],
    });
    const file = bookFile("Barn.xlsx", [s]);
    await runAo(["open", file], NO_RENDERER);
    await edited(file, "sheets/Store.md", (t) => t.replaceAll(/=B(\d)\*50/gu, "=B$1*60"));
    expect(filling(file)).toEqual(["Weight =B2*60"]);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    expect(m.model.sheets[0]?.tables[0]?.columns[2]?.totalsFunction).toBe("sum");
    expect(m.model.sheets[0]?.cells.get(4, 3)?.formula?.stored).toBe("SUBTOTAL(109,Harvest[Weight])");
  });
});
