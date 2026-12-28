// A column formula's range line and, after it, a cell line giving one of its cells a formula or value of its own:
// saving the same lines again writes nothing, and the cell keeps its own wherever it sits in the range, whether or not
// either line changed since the folder was laid out. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const GEARS = ["spool", "rivet", "gasket", "bolt", "sprocket", "pulley", "cam"];
const TALLY = [4, 7, 2, 9, 3, 5, 6];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Rows 2 to `last` of gears and tallies, under a heading row, as cell lines. */
const rows = (last: number): string[] => [
  "A1: Gear",
  "B1: Tally",
  "C1: Dues",
  ...GEARS.slice(0, last - 1).flatMap((g, k) => [`A${k + 2}: ${g}`, `B${k + 2}: ${TALLY[k] ?? 0}`]),
];

/** A new workbook. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Gears.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** `lines` written over the sheet file and saved: the receipt. */
async function save(file: string, lines: readonly string[]): Promise<string> {
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

/** Column C's cells from row 2 to `last` of the saved sheet: each one's formula as stored, or its number. */
function column(file: string, last: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return Array.from({ length: last - 1 }, (_, k) => {
    const c = s?.cells.get(k + 2, 3);
    const [f, v] = [c?.formula?.stored, c?.cached];
    return f === undefined ? `${v?.kind === "number" ? v.n : ""}` : `=${f}`;
  });
}

/** Column C's formula `=B{row}*10` in rows 2 to `last`, but each row of `own` with its own text. */
const expected = (last: number, own: Readonly<Record<number, string>>): string[] =>
  Array.from({ length: last - 1 }, (_, k) => own[k + 2] ?? `=B${k + 2}*10`);

describe("a cell line after a column formula's range line, saved twice", () => {
  it.each([
    ["first", 2],
    ["in the middle", 4],
    ["last but one", 7],
    ["last", 8],
  ])("keeps its own formula with the cell %s in the range", async (_, row) => {
    const lines = [...rows(8), "C2:C8: =B2*10", `C${row}: =B${row}*10+500`];
    const file = await book();
    await save(file, lines);
    const want = expected(8, { [row]: `=B${row}*10+500` });
    expect(column(file, 8)).toEqual(want);
    const again = await save(file, lines);
    expect(column(file, 8)).toEqual(want);
    expect(again).toMatch(/^Nothing written/u);
    expect(again).not.toMatch(new RegExp(`C${row}(:C\\d+)? filled`, "u"));
  });

  it("keeps a typed value of its own", async () => {
    const lines = [...rows(8), "C2:C8: =B2*10", "C7: 77"];
    const file = await book();
    await save(file, lines);
    const again = await save(file, lines);
    expect(column(file, 8)).toEqual(expected(8, { 7: "77" }));
    expect(again).toMatch(/^Nothing written/u);
  });

  it("keeps two cells' own formulas in one range", async () => {
    const lines = [...rows(8), "C2:C8: =B2*10", "C3: =B3*10+500", "C7: =B7*10+500"];
    const file = await book();
    await save(file, lines);
    const again = await save(file, lines);
    expect(column(file, 8)).toEqual(expected(8, { 3: "=B3*10+500", 7: "=B7*10+500" }));
    expect(again).toMatch(/^Nothing written/u);
  });

  it("keeps an own formula while a new row's cell takes one of its own", async () => {
    const lines = [...rows(7), "C2:C7: =B2*10", "C6: =B6*10+500"];
    const file = await book();
    await save(file, lines);
    await save(file, [...rows(8), "C2:C8: =B2*10", "C6: =B6*10+500", "C8: =B8*10+700"]);
    expect(column(file, 8)).toEqual(expected(8, { 6: "=B6*10+500", 8: "=B8*10+700" }));
  });

  it("keeps an own formula whose line stays when the range line takes another formula", async () => {
    const lines = [...rows(8), "C2:C8: =B2*10", "C7: =B7*10+500"];
    const file = await book();
    await save(file, lines);
    const text = await save(file, [...rows(8), "C2:C8: =B2*20", "C7: =B7*10+500"]);
    const want = Array.from({ length: 7 }, (_, k) => (k === 5 ? "=B7*10+500" : `=B${k + 2}*20`));
    expect(column(file, 8)).toEqual(want);
    expect(text).toMatch(/C7 keeps line \d+'s =B7\*10\+500, not line \d+'s =B7\*20/u);
  });
});

describe("the receipt for a cell with its own line amid a column formula", () => {
  it("names the line the cell keeps and gives no formula to write over it", async () => {
    const lines = [...rows(8), "C2:C8: =B2*10", "C4: =B4*10+500"];
    const file = await book();
    await save(file, lines);
    const text = await save(file, [...rows(8), "C2:C8: =B2*20", "C4: =B4*10+500"]);
    const want = Array.from({ length: 7 }, (_, k) => (k === 2 ? "=B4*10+500" : `=B${k + 2}*20`));
    expect(column(file, 8)).toEqual(want);
    expect(text).toMatch(/C4 keeps line \d+'s =B4\*10\+500, not line \d+'s =B4\*20/u);
    expect(text).not.toMatch(/write =B4\*20/u);
  });
});
