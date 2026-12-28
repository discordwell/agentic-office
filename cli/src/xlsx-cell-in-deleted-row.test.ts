// A cell line that writes a cell of a row a delete line of the same save deletes: the row is deleted, and the cell line
// is named not written with where its address points once the delete is written, not written and lost with its row,
// nor taken for a change made to the workbook under the delete. Each result is read from the saved file.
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

/** Sheet "Transom": a header and four panes, each with its count. */
function transom(): XSheet {
  const s = new XSheet("Transom");
  s.line(1, 1, [{ v: "pane" }, { v: "count" }]);
  const panes: [string, number][] = [
    ["umber", 4],
    ["sienna", 5],
    ["ochre", 2],
    ["sepia", 3],
  ];
  panes.forEach(([pane, n], k) => s.line(2 + k, 1, [{ v: pane }, { v: n }]));
  return s;
}

/** Column A and C of rows 2 to 5 as the saved file holds them, "" for an empty cell. */
function columnsOf(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 3, 4, 5].flatMap((row) =>
    [1, 3].map((col) => {
      const v = s?.cells.get(row, col)?.cached;
      return v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
    }),
  );
}

/** The book opened, `lines` added to its sheet file under a line deleting row 3, and saved: the receipt and the file. */
async function savedWith(lines: string): Promise<[string, string]> {
  const file = bookFile("Transom.xlsx", [transom()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Transom.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}delete rows 3\n${lines}\n`);
  return [(await runAo(["save", file], NO_RENDERER)).text, file];
}

const WHY =
  "row 3 is one this save deletes (line 8), and its cells go with it: once the delete is written, A3 is the cell of the row that takes its place";

describe("a cell line in a row a delete line of the same save deletes", () => {
  it("is named not written, and the row is deleted, where it named the row's label", async () => {
    const [receipt, file] = await savedWith("A3: russet");
    expect(receipt).not.toContain("changed under this line");
    expect(receipt).toContain(`line 9: A3: russet: ${WHY}`);
    expect(columnsOf(file)).toEqual(["umber", "", "ochre", "", "sepia", "", "", ""]);
  });

  it("is named not written, where it named another cell of the row", async () => {
    const [receipt, file] = await savedWith("C3: 9");
    expect(receipt).not.toMatch(/C3 \(empty\) → 9$/mu);
    expect(receipt).toContain("line 9: C3: 9: row 3 is one this save deletes (line 8)");
    expect(columnsOf(file)).toEqual(["umber", "", "ochre", "", "sepia", "", "", ""]);
  });
});
