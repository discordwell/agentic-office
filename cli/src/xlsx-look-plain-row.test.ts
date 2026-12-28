// A row a save inserts takes the look of the row above it, a plain row's plainness too: a look line over most of a
// block's rows does not reach a row inserted under a plain row below its range, though its look is now the one most
// of the column's values show. Each result is read from the saved file's styles.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { columnLetters } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Dovecot": a perch a row with its squabs and twice that in rows 2 to 6, then a tally of the squabs. */
function dovecot(): XSheet {
  const s = new XSheet("Dovecot");
  s.line(1, 1, ["Perch", "Squabs", "Clutch"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["Tumbler", 3],
    ["Pouter", 2],
    ["Fantail", 1],
    ["Jacobin", 4],
    ["Owlet", 2],
  ];
  rows.forEach(([perch, n], k) =>
    s.line(k + 2, 1, [{ v: perch }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(7, 1, [{ v: "Tally" }, { f: "SUM(B2:B6)", v: 12 }]);
  return s;
}

/** The workbook opened, lines put right under the line of each row named, a look line added, saved: the receipt. */
async function saved(
  under: Readonly<Record<number, readonly string[]>>,
  look: string,
): Promise<{ file: string; receipt: string }> {
  const file = bookFile("Dovecot.xlsx", [dovecot()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Dovecot.md");
  const lines = readFileSync(sheet, "utf8").trimEnd().split("\n");
  const row = (l: string): number => Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
  expect(lines.filter((l) => row(l) > 0)).toHaveLength(7);
  writeFileSync(sheet, `${lines.flatMap((l) => [l, ...(under[row(l)] ?? [])]).join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${look}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text };
}

/** Each row of the saved sheet with an italic cell: its first cell's text, then those cells' letters. */
function italic(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const s = model.sheets[0];
  const [bottom, right] = [s?.used?.bottom ?? 0, s?.used?.right ?? 0];
  const has = (row: number, col: number): boolean => {
    const c = s?.cells.get(row, col);
    return c !== undefined && model.styles.classOf(c.xf)?.font.italic === true;
  };
  return Array.from({ length: bottom }, (_, k) => k + 1).flatMap((row) => {
    const cols = Array.from({ length: right }, (_, k) => k + 1).filter((col) => has(row, col));
    const name = s?.cells.get(row, 1)?.cached;
    const text = name?.kind === "text" ? name.s : "";
    const letters = cols.map((c) => columnLetters(c)).join(" ");
    return cols.length === 0 ? [] : [`${row} ${text} ${letters}`];
  });
}

/** Rows 3 to 5 as laid out, three of the block's five data rows, italic. */
const MOST = "A3:C5: italic";

/** As the save leaves the sheet with rows put in after 1 and 3: rows 4 to 7, the one put in after 3 among them. */
const GROWN = ["4 Pouter A B C", "5 Racer A B C", "6 Fantail A B C", "7 Jacobin A B C"];

describe("a row inserted under a plain row, below a look line over most of the block", () => {
  it("stays plain, its typed cells and its filled formula too, by insert lines", async () => {
    const { file, receipt } = await saved(
      {
        1: ["insert 1 row after 1", "A2: Runt", "B2: 1"],
        3: ["insert 1 row after 3", "A4: Racer", "B4: 2"],
        6: ["insert 1 row after 6", "A7: Homer", "B7: 3"],
      },
      MOST,
    );
    expect(italic(file)).toEqual(GROWN);
    expect(receipt).toContain("format.md line 7: italic, on A4:C7 as the file now numbers it");
  });

  it("stays plain by `+ |` lines", async () => {
    const { file } = await saved(
      { 1: ["+ | Runt | 1"], 3: ["+ | Racer | 2"], 6: ["+ | Homer | 3"] },
      MOST,
    );
    expect(italic(file)).toEqual(GROWN);
  });
});
