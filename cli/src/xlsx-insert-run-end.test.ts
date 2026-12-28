// A row inserted at the end of a run of rows that hold one formula takes that run's formula, though the column holds
// another in the block above: the row above it and the one above that hold it. The other block's formula there left out
// a rise the block's rows all carry, and a column with no formula most of its rows hold was left empty, both unsaid.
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

/** Sheet "Towpath": a rise in B1, a header in row 3, `plain` rows of hands × rate, a subtotal, then `raised` rows of
 * hands × rate × (1 + rise) and their subtotal; `gap` leaves a row empty between the blocks. */
function towpath(plain: number, raised: number, gap: boolean): string {
  const s = new XSheet("Towpath");
  s.line(1, 1, [{ v: "Rise" }, { v: 0.2 }]);
  s.line(3, 1, ["Capstan", "Hands", "Rate", "Fee"].map((v) => ({ v, s: { font: { bold: true } } })));
  let r = 4;
  const block = (rows: number, tail: string, by: number): void => {
    const top = r;
    for (; r < top + rows; r++)
      s.line(r, 1, [{ v: `Capstan ${r}` }, { v: r }, { v: 30 }, { f: `B${r}*C${r}${tail}`, v: r * 30 * by }]);
    s.put(r, 1, { v: "Subtotal" });
    s.put(r, 4, { f: `SUM(D${top}:D${r - 1})`, v: Array.from({ length: rows }, (_, k) => (top + k) * 30 * by).reduce((a, b) => a + b, 0) });
    r += gap ? 2 : 1;
  };
  block(plain, "", 1);
  block(raised, "*(1+$B$1)", 1.2);
  return bookFile("Towpath.xlsx", [s]);
}

/** The workbook opened, `edit` made in its sheet's file and saved: the receipt, and column D's `cells`. */
async function saved(file: string, edit: (text: string) => string, cells: readonly number[]): Promise<{ text: string; d: (string | undefined)[] }> {
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Towpath.md");
  const was = readFileSync(path, "utf8");
  const now = edit(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const at = (row: number) => m.model.sheets[0]?.cells.get(row, 4);
  return {
    text: r.text,
    d: cells.map((row) => {
      const [f, v] = [at(row)?.formula?.stored, at(row)?.cached];
      return f === undefined ? undefined : `=${f} → ${v?.kind === "number" ? Math.round(v.n) : ""}`;
    }),
  };
}

describe("a row inserted at the end of a block whose column holds another formula in the block above", () => {
  it("takes its own block's formula, though most of the column holds the other", async () => {
    const add = (t: string): string => t.replace(/(\n15 \| [^\n]*\n)/u, "$1+ | Capstan new | 10 | 30\n");
    const { d } = await saved(towpath(8, 3, false), add, [15, 16, 17]);
    expect(d).toEqual(["=B15*C15*(1+$B$1) → 540", "=B16*C16*(1+$B$1) → 360", "=SUM(D13:D16) → 1872"]);
  });

  it("takes it where no formula is most of the column's, and the receipt says so", async () => {
    const add = (t: string): string => t.replace(/(\n12 \| [^\n]*\n)/u, "$1+ | Capstan new | 10 | 30\n");
    const { d, text } = await saved(towpath(4, 4, false), add, [12, 13, 14]);
    expect(d).toEqual(["=B12*C12*(1+$B$1) → 432", "=B13*C13*(1+$B$1) → 360", "=SUM(D9:D13) → 1872"]);
    expect(text).toContain("Towpath!D13 takes the formula of D12, as D11 does");
  });

  it("takes it in a block under an empty row, which the folder shows a cell a line", async () => {
    const add = (t: string): string =>
      t.replace("\nA14: Subtotal\n", "\ninsert 1 row after 13\nA14: Capstan new\nB14: 10\nC14: 30\nA14: Subtotal\n");
    const { d } = await saved(towpath(4, 4, true), add, [13, 14]);
    expect(d).toEqual(["=B13*C13*(1+$B$1) → 468", "=B14*C14*(1+$B$1) → 360"]);
  });
});
