// A formula typed on a `+ |` line is read in the folder's numbers, as a cell line under an insert line is: the number
// of its own new row names that row, and every other reference names a row as the folder shows it, wherever the
// save's inserts and deletes leave it. One that names a row the save deletes leaves its row uninserted, with why.
// Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const STALLS: readonly (readonly [string, number])[] = [
  ["ash", 4],
  ["beech", 2],
  ["cedar", 1],
  ["deodar", 5],
  ["elder", 2],
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Five stalls and their crates in rows 2 to 6, a total in row 7; saved and opened anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Stalls.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = STALLS.flatMap(([name, n], k) => [`A${k + 2}: ${name}`, `B${k + 2}: ${n}`]);
  const lines = ["A1: Stall", "B1: Crates", ...rows, "A7: Total", "B7: =SUM(B2:B6)"];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** The sheet file with `change` applied, then saved: the receipt. */
async function save(file: string, change: (text: string) => string): Promise<string> {
  writeFileSync(sheetPath(file), change(readFileSync(sheetPath(file), "utf8")));
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** Each of `cells` of the saved sheet: its formula as stored and its value, or its value. */
function saved(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

/** A `+ |` line under deodar's row 5 whose formulas read its own row 6, row 5, the total's row 7 and row 4. */
const plus = (t: string): string =>
  t.replace(/(\n5 \| deodar[^\n]*\n)/u, "$1+ | fir | 3 | =B6*10 | =B5*10 | =B7*10 | =B4*10\n");

describe("a formula on a `+ |` line", () => {
  it("names its own row by the row's new number and every other row as the folder shows it", async () => {
    const file = await book();
    await save(file, plus);
    expect(saved(file, ["A6", "C6", "D6", "E6", "F6", "A8", "B8"])).toEqual([
      "fir",
      "=B6*10 → 30",
      "=B5*10 → 50",
      "=B8*10 → 170",
      "=B4*10 → 10",
      "Total",
      "=SUM(B2:B7) → 17",
    ]);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });

  it("reads the rows as the folder shows them when the save deletes a row above", async () => {
    const file = await book();
    await save(file, (t) => plus(t).replace(/\n2 \| ash[^\n]*\n/u, "\n"));
    expect(saved(file, ["A5", "C5", "D5", "E5", "F5", "A7", "B7"])).toEqual([
      "fir",
      "=B5*10 → 30",
      "=B4*10 → 50",
      "=B7*10 → 130",
      "=B3*10 → 10",
      "Total",
      "=SUM(B2:B6) → 13",
    ]);
  });

  it("leaves its row uninserted when it names a row the save deletes, and says why", async () => {
    const file = await book();
    const text = await save(file, (t) =>
      t
        .replace(/(\n5 \| deodar[^\n]*\n)/u, "$1+ | fir | 3 | =B2*10\n")
        .replace(/\n2 \| ash[^\n]*\n/u, "\n"),
    );
    expect(text).toMatch(
      /C6: =B2\*10: B2 in =B2\*10 names row 2 \("ash"\) as laid out, which this save deletes, so the row is not inserted/u,
    );
    expect(saved(file, ["A2", "A5", "A6"])).toEqual(["beech", "elder", "Total"]);
  });
});
