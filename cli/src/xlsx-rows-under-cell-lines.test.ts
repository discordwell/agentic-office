// Rows the folder shows a cell a line (they stand under a title and no header row, so they do not read as a table)
// written back as row lines with new rows under them: each new row takes the looks the last old row and the one
// above it share, a date's and a sum's number format, as rows under a block do, and the receipt says so.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/**
 * Row `k` from 2: a lot, a holder, a plot (a number kept as text, or a name), a due date and a rent. The lot is words,
 * as holders right beside figures would be indented by the save, a look all the rows share.
 */
const rowOf = (k: number): string[] => [
  `Lot ${k - 1}`,
  `Oxgang ${k}`,
  k % 3 === 0 ? "Brockle Garth" : `'${10 + k}`,
  `2031-04-${String(k).padStart(2, "0")}`,
  `${5 + k}.50`,
];

/** Each cell's number format in columns D and E of the rows, and "bold" where it is. */
function formats(file: string, rows: readonly number[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return rows.flatMap((row) =>
    [4, 5].map((col) => {
      const c = s?.cells.get(row, col);
      const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
      return `${row}:${col} ${k?.numberFormat.code ?? "General"}${k?.font.bold === true ? " bold" : ""}`;
    }),
  );
}

/** Lots 1 to 6 a cell a line, with the looks given, saved; then written back as row lines with two rows more. */
async function rewritten(looks: readonly string[]): Promise<{ file: string; receipt: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Pattens.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  const title = "A1: Lots and their rents";
  const old = [2, 3, 4, 5, 6, 7];
  const cells = old.flatMap((k) => rowOf(k).map((v, j) => `${"ABCDE"[j]}${k}: ${v}`));
  writeFileSync(sheet, `# Sheet1\n${[title, ...cells].join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(readFileSync(sheet, "utf8")).not.toMatch(/^## /mu);

  const rows = [...old, 8, 9].map((k) => `${k} | ${rowOf(k).join(" | ")}`);
  const block = ["## A2:E9: a row a line, its cells in columns A to E", ...rows];
  writeFileSync(sheet, `# Sheet1\n${[title, ...block].join("\n")}\n`);
  return { file, receipt: (await runAo(["save", file], NO_RENDERER)).text };
}

it("gives rows written under rows shown a cell a line the looks of the rows above them", async () => {
  const { file, receipt } = await rewritten(["D2:D7: number dd/mm/yy", "E2:E7: number #,##0.00"]);
  expect(receipt).toContain("looks from row 7");
  expect(formats(file, [7, 8, 9])).toEqual([
    "7:4 dd/mm/yy",
    "7:5 #,##0.00",
    "8:4 dd/mm/yy",
    "8:5 #,##0.00",
    "9:4 dd/mm/yy",
    "9:5 #,##0.00",
  ]);
});

it("gives no look a last row holds alone, as a total's, to the rows written under it", async () => {
  const looks = ["D2:D7: number dd/mm/yy", "E2:E7: number #,##0.00", "D7:E7: bold"];
  // The names of column B are set in beside the lots' numbers, a look the last two rows share, so rows 8 and 9 take that.
  const { file } = await rewritten(looks);
  expect(formats(file, [7, 8, 9])).toEqual([
    "7:4 dd/mm/yy bold",
    "7:5 #,##0.00 bold",
    "8:4 yyyy-mm-dd",
    "8:5 General",
    "9:4 yyyy-mm-dd",
    "9:5 General",
  ]);
});
