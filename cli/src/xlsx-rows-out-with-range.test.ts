// Rows a table's key formula runs on into, past its last row with data, taken out by their lines in a save that also
// cuts the formula's range line back to the last row with data, or changes the formula: what those rows read as is that
// formula's value, which the save itself takes away. The rows are deleted, and the receipt never says that the workbook
// changed, which a save refuses before it reads a line. Everything is read from the saved file.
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
const TWINES = [["Jute", 4], ["Sisal", 6], ["Hemp", 1]] as const;

/** Sheet "Twines": a twine and its spools on rows 3 to 5, with a key of both in column C down to row 7. */
function twines(): XSheet {
  const s = new XSheet("Twines");
  s.line(1, 1, [{ v: "Twines by spools" }]);
  s.line(2, 1, ["Twine", "Spools", "Key"].map((v) => ({ v })));
  for (let r = 3; r <= 7; r++) {
    const [twine, spools] = TWINES[r - 3] ?? ["", ""];
    if (twine !== "") s.line(r, 1, [{ v: twine }, { v: spools }]);
    s.put(r, 3, { f: `A${r}&"_"&B${r}`, v: `${twine}_${spools}` });
  }
  return s;
}

/** The sheet saved with each [from, to] put in place in its file: the exit, columns A and C, and any line refused. */
async function saved(swaps: readonly (readonly [RegExp, string])[]): Promise<Record<string, unknown>> {
  const file = bookFile("Twines.xlsx", [twines()]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Twines.md");
  let text = readFileSync(path, "utf8");
  for (const [from, to] of swaps) {
    expect(text).toMatch(from);
    text = text.replace(from, to);
  }
  writeFileSync(path, text);
  const said = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets[0]?.cells;
  const shown = (row: number, col: number): string => {
    const v = cells?.get(row, col)?.cached;
    return v?.kind === "text" ? v.s : "";
  };
  const rows = [3, 4, 5, 6, 7].map((row) => `${shown(row, 1)} ${shown(row, 3)}`.trim());
  return { exit: said.exit, rows, refused: said.text.split("\n").filter((l) => /changed under|not written/u.test(l)) };
}

const EMPTY_ROWS = [[/^6 \|.*\n/mu, ""], [/^7 \|.*\n/mu, ""]] as const;

describe("rows past the last with data taken out by their lines", () => {
  it("are deleted with their formula's range line cut back to the last row with data", async () => {
    expect(await saved([...EMPTY_ROWS, [/^C3:C7: /mu, "C3:C5: "]])).toEqual({
      exit: 0,
      rows: ["Jute Jute_4", "Sisal Sisal_6", "Hemp Hemp_1", "", ""],
      refused: [],
    });
  });

  it("are deleted with their formula changed on its line over all of them", async () => {
    expect(await saved([...EMPTY_ROWS, [/^C3:C7: .*$/mu, 'C3:C7: =A3&"/"&B3']])).toEqual({
      exit: 0,
      rows: ["Jute Jute/4", "Sisal Sisal/6", "Hemp Hemp/1", "", ""],
      refused: [],
    });
  });
});
