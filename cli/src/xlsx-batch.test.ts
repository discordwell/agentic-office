// A workbook save goes to the core as one batch: a look goes onto a cell the same save writes, and onto a range the
// same save fills; a line the core refuses is named with its reason and holds back no other line of the batch.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import type { CellModel } from "@agentic-office/service/core/sml";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const appended = (path: string, lines: readonly string[]): void =>
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);

/** Sheet "Log": a header, then rows 2 to 6 of an item and an amount, column C empty. */
function log(): XSheet {
  const s = new XSheet("Log");
  s.line(1, 1, [{ v: "Item" }, { v: "Amount" }, { v: "Twice" }]);
  for (let r = 2; r <= 6; r++) s.line(r, 1, [{ v: `item ${r}` }, { v: r * 10 }]);
  return s;
}

async function opened(): Promise<{ file: string; sheet: string; format: string }> {
  const file = bookFile("Log.xlsx", [log()]);
  await runAo(["open", file], NO_RENDERER);
  return {
    file,
    sheet: join(`${file}.ao`, "sheets/Log.md"),
    format: join(`${file}.ao`, "format.md"),
  };
}

function cellsOf(file: string): (row: number, col: number) => CellModel | undefined {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return (row, col) => s?.cells.get(row, col);
}

describe("a workbook save as one batch", () => {
  it("writes a cell's new value and a look on it, and a filled range and a look over it", async () => {
    const f = await opened();
    appended(f.sheet, ["B7: 250", "C2:C6: =B2*2"]);
    appended(f.format, ["B7: bold", "C2:C6: fill FFF2CC"]);
    const saved = await runAo(["save", f.file], NO_RENDERER);
    const cell = cellsOf(f.file);
    const looks = readFileSync(f.format, "utf8");
    expect({
      exit: saved.exit,
      b7: cell(7, 2)?.cached,
      c6: cell(6, 3)?.formula?.stored ?? null,
      bold: /^B7: bold$/mu.test(looks),
      filled: /^C2:C6: fill FFF2CC$/mu.test(looks),
    }).toEqual({
      exit: 0,
      b7: { kind: "number", n: 250 },
      c6: "B6*2",
      bold: true,
      filled: true,
    });
  });

  it("names a line the core refuses with its reason and writes the others", async () => {
    const f = await opened();
    appended(f.sheet, ["D2: =D2+1", "B7: 250", "C2:C6: =B2*2"]);
    appended(f.format, ["B7: bold"]);
    const saved = await runAo(["save", f.file], NO_RENDERER);
    const cell = cellsOf(f.file);
    expect({
      exit: saved.exit,
      head: saved.text.split("\n")[0],
      why: saved.text.includes("would read itself"),
      d2: cell(2, 4) ?? null,
      b7: cell(7, 2)?.cached,
      c6: cell(6, 3)?.formula?.stored ?? null,
      bold: /^B7: bold$/mu.test(readFileSync(f.format, "utf8")),
    }).toEqual({
      exit: 1,
      head: "Saved Log.xlsx: 3 changes written, 1 not. Its pages are not drawn.",
      why: true,
      d2: null,
      b7: { kind: "number", n: 250 },
      c6: "B6*2",
      bold: true,
    });
  });
});
