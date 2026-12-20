// A sheet whose rows below its last value hold thousands of cells with a look and nothing else, as a look pasted down
// a column leaves, says so in its facts, with the line that takes them out of the file: the cell count in the sheet's
// first line counts only cells with content, so nothing else in the folder shows what makes the file large. A sheet
// with a few such cells gets no such line.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHADE = { fill: "EEF3FA", border: "thin" } as const;

/** Sheet "Lazarette": three hawsers and their skeins, then `empty` rows of four shaded cells that hold nothing. */
function lazarette(empty: number): XSheet {
  const s = new XSheet("Lazarette");
  s.line(1, 1, [{ v: "Hawser" }, { v: "Skeins" }]);
  ["Marline", "Sisal", "Jute"].forEach((h, k) => s.line(k + 2, 1, [{ v: h }, { v: 4 + k }]));
  for (let r = 5; r < 5 + empty; r++)
    s.line(r, 1, [{ s: SHADE }, { s: SHADE }, { s: SHADE }, { s: SHADE }]);
  return s;
}

async function sheetFile(empty: number): Promise<string> {
  const file = bookFile("Lazarette.xlsx", [lazarette(empty)]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "sheets", "Lazarette.md"), "utf8");
}

describe("a sheet's rows that hold a look and no value", () => {
  it("are named in its facts with the line that deletes them, where they are thousands of cells", async () => {
    expect(await sheetFile(3000)).toContain(
      "# 12,000 cells below row 4 hold a look and no value, down to row 3004: if nothing there is needed, `delete rows 5 to 3004` takes them out of the file\n",
    );
  });

  it("are not named where they are few", async () => {
    expect(await sheetFile(40)).not.toContain("hold a look and no value");
  });
});
