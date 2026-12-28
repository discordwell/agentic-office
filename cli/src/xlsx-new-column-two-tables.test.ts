// One new column goes through two tables that stand one under the other. The header and the formula of its insert line
// go to one of them: the table whose first row of data the formula names, else the first. The receipt names the other,
// which is left with the new column's cells empty, and the lines that fill it. Each result is read from the saved file.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

const rows = (from: number, head: string, name: string): string[] => [
  `${from} | ${head}`,
  ...[1, 2, 3].map((k) => `${from + k} | ${name} ${k} | ${k * 10} | ${k * 3} | =B${from + k}-C${from + k}`),
];

/** Three days under a header in A1:D4 and three nights under theirs in A7:D10, whose header is `second`. */
async function book(second = "Night | In | Out | Net"): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Till.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(sheetPath(file), `${[...rows(1, "Day | In | Out | Net", "Day"), ...rows(7, second, "Night")].join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The receipt of a save with `lines` typed at the end of the sheet's file. */
async function saved(file: string, ...lines: string[]): Promise<string> {
  writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

/** The cells of `col` in rows 1 to 4 and 7 to 10: a formula as stored with its value, else the value. */
function column(file: string, col: string): string[][] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const cell = (row: number): string => {
    const c = s?.cells.get(row, col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  };
  return [
    [1, 2, 3, 4],
    [7, 8, 9, 10],
  ].map((at) => at.map(cell));
}

const EMPTY = ["", "", "", ""];
const DAYS = ["Twice", "=B2*2 → 20", "=B3*2 → 40", "=B4*2 → 60"];
const NIGHTS = ["Twice", "=B8*2 → 20", "=B9*2 → 40", "=B10*2 → 60"];

it("the receipt names the second table and the lines that fill the new column there", async () => {
  const file = await book();
  const text = await saved(file, 'insert 1 column after B · header "Twice" · formula =B2*2');
  expect(column(file, "C")).toEqual([DAYS, EMPTY]);
  expect(text).toContain(
    "the header and the formula went to the table in A1:E4 alone, and C7:C10 of the table in A7:E10 is empty: for them there too, write `C7: Twice` and `C8:C10: =B8*2`",
  );
  await saved(file, "C7: Twice", "C8:C10: =B8*2");
  expect(column(file, "C")).toEqual([DAYS, NIGHTS]);
});

it("a formula for the second table's first row goes to the second table", async () => {
  const file = await book();
  const text = await saved(file, 'insert 1 column after B · header "Twice" · formula =B8*2');
  expect(column(file, "C")).toEqual([EMPTY, NIGHTS]);
  expect(text).toContain(
    "went to the table in A7:E10 alone, and C1:C4 of the table in A1:E4 is empty: for them there too, write `C1: Twice` and `C2:C4: =B2*2`",
  );
});

it("a running balance for the second table reads the row above it there", async () => {
  const file = await book();
  await saved(file, 'insert 1 column after C · header "Balance" · formula =N(D7)+B8-C8');
  expect(column(file, "D")).toEqual([EMPTY, ["Balance", "=N(D7)+B8-C8 → 7", "=N(D8)+B9-C9 → 21", "=N(D9)+B10-C10 → 42"]]);
});

it("a header alone is named for the second table alone", async () => {
  const text = await saved(await book(), 'insert 1 column after B · header "Remark"');
  expect(text).toContain(
    "the header went to the table in A1:E4 alone, and C7:C10 of the table in A7:E10 is empty: for it there too, write `C7: Remark`",
  );
});

it("past the last column of both the second table is named as well", async () => {
  const text = await saved(await book(), 'insert 1 column after D · header "Twice" · formula =B2*2');
  expect(text).toContain("and E7:E10 beside the table in A7:D10 is empty: for them there too, write `E7: Twice` and `E8:E10: =B8*2`");
});

it("a second table of other columns is given no formula to copy", async () => {
  const text = await saved(await book("Night | Doors | Out | Net"), 'insert 1 column after B · header "Twice" · formula =B2*2');
  expect(text).toContain("C7:C10 of the table in A7:E10 is empty: give it a header on `C7: …`, and its rows what they hold");
});

it("nothing is said of a second table the save fills on lines of its own", async () => {
  const file = await book();
  const text = await saved(file, 'insert 1 column after B · header "Twice" · formula =B2*2', "C7: Twice", "C8:C10: =B8*2");
  expect(column(file, "C")).toEqual([DAYS, NIGHTS]);
  expect(text).not.toContain("alone, and");
});
