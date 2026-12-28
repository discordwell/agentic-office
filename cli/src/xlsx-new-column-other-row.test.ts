// A new column's formula goes in from the first row of its list. Written for a row further down the list, it goes in as
// that row has it, so each row reads its own, not the next one's, and the receipt says so; one that names two rows, a
// cell alone or the first row goes in as written; and one for an empty row under the list is not written, with the
// formula to write. Each result is read from the saved file.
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

/** What `lines` make of column D of a list of barges with their tons and rate, in rows 2 to 5: each value, and what ao said. */
async function columnOf(...lines: string[]): Promise<{ exit: number; text: string; values: (number | string | null)[] }> {
  const s = new XSheet("Tolls");
  const rows = [["Teasel", 10, 3], ["Burdock", 20, 4], ["Clover", 30, 5], ["Sorrel", 40, 6]] as const;
  for (const [k, row] of [["Barge", "Tons", "Rate"], ...rows].entries()) s.line(k + 1, 1, row.map((v) => ({ v })));
  const file = bookFile("Tolls.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets/Tolls.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const values = [2, 3, 4, 5].map((row) => {
    const v = m.model.sheets[0]?.cells.get(row, 4)?.cached;
    return v?.kind === "number" ? v.n : v?.kind === "text" ? v.s : null;
  });
  return { exit, text, values };
}

const column = (formula: string): string => `insert 1 column after C · header "Toll" · formula ${formula}`;

describe("a new column's formula", () => {
  it("written for the second row of the list reads each row's own cells, and the receipt says how it went in", async () => {
    const { exit, text, values } = await columnOf(column("=B3*C3"));
    expect(exit).toBe(0);
    expect(values).toEqual([30, 80, 150, 240]);
    expect(text).toContain("D2:D5 filled with =B2*C2");
    expect(text).toMatch(/line \d+: `=B3\*C3` was written for row 3, and a new column's formula goes in from the first row of the list, row 2: it went in as `=B2\*C2` there/u);
  });

  it("keeps the rows it names with a $", async () => {
    const { values } = await columnOf(column("=B4/SUM(B$2:B$5)"));
    expect(values).toEqual([0.1, 0.2, 0.3, 0.4]);
  });

  it("goes in as written for the first row, for two rows, and for a cell alone", async () => {
    const said = /was written for row/u;
    const first = await columnOf(column("=B2*C2"));
    expect(first.values).toEqual([30, 80, 150, 240]);
    const step = await columnOf(column('=IF(B3="","",B3-B2)'));
    expect(step.values).toEqual([10, 10, 10, ""]);
    const next = await columnOf(column("=B3"));
    expect(next.values.slice(0, 3)).toEqual([20, 30, 40]);
    for (const { text } of [first, step, next]) expect(text).not.toMatch(said);
  });

  it("is not written for an empty row under the list, and the formula to write is given", async () => {
    const { exit, text, values } = await columnOf(column("=B9*C9"));
    expect(exit).toBe(1);
    expect(values).toEqual([null, null, null, null]);
    expect(text).toContain("`=B9*C9` reads row 9, which holds nothing: a new column's formula is written for the first row of the list, row 2, as `formula =B2*C2`");
  });

  it("reads each row's own cells beside a row the same save puts in", async () => {
    const { values } = await columnOf(column("=B3*C3"), "insert 1 row after 1", "A2: Comfrey", "B2: 5", "C2: 2");
    expect(values).toEqual([10, 30, 80, 150]);
  });
});
