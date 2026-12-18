// A table a workbook's save makes, and a formula over its column written in the same save: the engine knows the
// table when it works the formulas out, so the formula's value is stored.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A workbook of one empty sheet, Store, opened, with `cells` and `looks` added to its folder. */
async function made(cells: readonly string[], looks: readonly string[]): Promise<string> {
  const file = bookFile("Barn.xlsx", [new XSheet("Store")]);
  await runAo(["open", file], NO_RENDERER);
  const add = (path: string, lines: readonly string[]): void => {
    const at = join(`${file}.ao`, path);
    writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  };
  add("sheets/Store.md", cells);
  add("format.md", looks);
  return file;
}

const SACKS = [
  "A1: Crop",
  "B1: Sacks",
  "A2: Oats",
  "B2: 7",
  "A3: Rye",
  "B3: 2",
  "A4: Corn",
  "B4: 9",
  "D1: Total",
  "D2: =SUM(Harvest[Sacks])",
];

describe("a formula over the column of a table the same save makes", () => {
  it("stores its value", async () => {
    const file = await made(SACKS, ["A1:B4: table Harvest"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const d2 = m.model.sheets[0]?.cells.get(2, 4);
    expect({
      exit: saved.exit,
      formula: d2?.formula?.stored,
      value: d2?.cached,
      unvalued: saved.text.includes("no stored value"),
    }).toEqual({
      exit: 0,
      formula: "SUM(Harvest[Sacks])",
      value: { kind: "number", n: 18 },
      unvalued: false,
    });
  });
});
