// A formula on a new column's insert line may name the column by its own letter, which the sheet as laid out gives to
// the column the new one moves. A running balance does: `insert 1 column after C · formula =N(D1)+B2-C2`. It reads the
// new column, as the same formula on a cell line does, unless that would have a cell read itself: then the letter is
// the old column's. Each result is read from the saved file.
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

/** What came in and went out on five days, each with a fee and what is left after it. */
async function book(): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Till.xlsx");
  await runAo(["new", file], NO_RENDERER);
  const rows = [2, 3, 4, 5, 6].map((r) => `${r} | Day ${r - 1} | ${r * 10} | ${r * 3} | ${r - 1} | =B${r}-C${r}-D${r}`);
  writeFileSync(sheetPath(file), `${["1 | Day | In | Out | Fee | Net", ...rows].join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The saved file after `lines` were typed at the end of its sheet's file, with the receipt. */
async function saved(file: string, ...lines: string[]): Promise<{ exit: number; text: string }> {
  writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}\n${lines.join("\n")}\n`);
  return await runAo(["save", file], NO_RENDERER);
}

/** Column `col`'s cells, row 1 to the last: a formula as stored with its value, else the value. */
function column(file: string, col: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return (s?.cells.rowNumbers() ?? []).map((row) => {
    const c = s?.cells.get(row, col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

const RUNNING = [
  "Balance",
  "=N(D1)+B2-C2 → 14",
  "=N(D2)+B3-C3 → 35",
  "=N(D3)+B4-C4 → 63",
  "=N(D4)+B5-C5 → 98",
  "=N(D5)+B6-C6 → 140",
];

it("a new column's running balance reads the new column, and the receipt gives the line for the old one", async () => {
  const file = await book();
  const r = await saved(file, 'insert 1 column after C · header "Balance" · formula =N(D1)+B2-C2');
  expect(r.exit, r.text).toBe(0);
  expect(column(file, "D")).toEqual(RUNNING);
  expect(column(file, "E")).toEqual(["Fee", "1", "2", "3", "4", "5"]);
  expect(r.text).toMatch(
    /line 11, D2: =N\(D1\)\+B2-C2, reads column D in D1 as the new column .*not as column D as laid out \("Fee"\), now column E; for that, write `D2:D6: =N\(E1\)\+B2-C2` once saved/u,
  );
  writeFileSync(sheetPath(file), readFileSync(sheetPath(file), "utf8").replace(/^D2:D6: .*$/mu, "D2:D6: =N(E1)+B2-C2"));
  const again = await runAo(["save", file], NO_RENDERER);
  expect(again.exit, again.text).toBe(0);
  expect(column(file, "D").slice(1, 3)).toEqual(["=N(E1)+B2-C2 → 14", "=N(E2)+B3-C3 → 22"]);
});

it("the sheet's own name before the letter changes nothing", async () => {
  const file = await book();
  const r = await saved(file, "insert 1 column after C · formula =N(Sheet1!D1)+B2-C2");
  expect(r.exit, r.text).toBe(0);
  expect(column(file, "D")[2]).toBe("=N(Sheet1!D2)+B3-C3 → 35");
});

it("a row put in by the same save takes its place in the running balance", async () => {
  const file = await book();
  const r = await saved(
    file,
    'insert 1 column after C · header "Balance" · formula =N(D1)+B2-C2',
    "insert 1 row after 4",
    "A5: Day 3, late",
    "B5: 8",
    "C5: 1",
  );
  expect(r.exit, r.text).toBe(0);
  expect(column(file, "D")).toEqual([
    ...RUNNING.slice(0, 4),
    "=N(D4)+B5-C5 → 70",
    "=N(D5)+B6-C6 → 105",
    "=N(D6)+B7-C7 → 147",
  ]);
});

it.each([
  ["=D2*2", "=E2*2 → 2", "=E3*2 → 4"],
  ["=D2-N(D1)", "=E2-N(E1) → 1", "=E3-N(E2) → 1"],
  ["=D2/SUM(D$2:D$6)", "=E2/SUM(E$2:E$6) → 0.06666666666666667", "=E3/SUM(E$2:E$6) → 0.13333333333333333"],
  ["=B2/D$3", "=B2/E$3 → 10", "=B3/E$3 → 15"],
])("%s would have a cell read itself, so the letter is the old column's", async (formula, first, second) => {
  const file = await book();
  const r = await saved(file, `insert 1 column after C · header "Part" · formula ${formula}`);
  expect(r.exit, r.text).toBe(0);
  expect(column(file, "D").slice(0, 3)).toEqual(["Part", first, second]);
  expect(r.text).not.toContain("not as column D");
});

it("past the last column the letter is the new column's alone", async () => {
  const file = await book();
  const r = await saved(file, 'insert 1 column after E · header "Balance" · formula =N(F1)+E2');
  expect(r.exit, r.text).toBe(0);
  expect(column(file, "F").slice(0, 4)).toEqual(["Balance", "=N(F1)+E2 → 13", "=N(F2)+E3 → 32", "=N(F3)+E4 → 57"]);
  expect(r.text).not.toContain("not as column F");
});

it("past the last column a formula that reads its own cell is not written", async () => {
  const file = await book();
  const r = await saved(file, 'insert 1 column after E · header "Twice" · formula =F2*2');
  expect(r.exit).toBe(1);
  expect(r.text).toContain("would read itself");
  expect(column(file, "F")).toEqual(["", "", "", "", "", ""]);
});

it("the line of a new column says where its header and its formula went, as saved", async () => {
  const file = await book();
  const r = await saved(file, 'insert 1 column after C · header "Twice" · formula =D2*2');
  expect(r.text).toContain("1 column inserted after column C: D1 → Twice, D2:D6 filled with =E2*2");
});
