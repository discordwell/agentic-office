// A look line new in format.md over rows whose last row a save's insert line puts a new row after: the look goes before
// the insert, and the new row takes the look of the row above it, so the file holds the look one row further than the
// line. The receipt names the cells the file holds it on; it named the line's range alone.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Tilth": a piece of gear a row, its bouts, in C twice them, rows 2 to 5. */
function tilth(): XSheet {
  const s = new XSheet("Tilth");
  s.line(1, 1, [{ v: "Gear" }, { v: "Bouts" }, { v: "Shillings" }]);
  const rows: [string, number][] = [
    ["Dibber", 3],
    ["Mattock", 1],
    ["Sickle", 4],
    ["Coulter", 2],
  ];
  rows.forEach(([gear, n], k) =>
    s.line(k + 2, 1, [{ v: gear }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  return s;
}

/** Whether column A's cell of each row 1 to 6 of the saved sheet is italic. */
function italicA(file: string): boolean[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [1, 2, 3, 4, 5, 6].map((row) => {
    const c = s?.cells.get(row, 1);
    return c !== undefined && m.model.styles.classOf(c.xf)?.font.italic === true;
  });
}

describe("a new look line over rows a new row is inserted right after", () => {
  it("says the look reaches the new row, as the file holds it", async () => {
    const file = bookFile("Tilth.xlsx", [tilth()]);
    await runAo(["open", file], COMMAND_ENV);
    const sheet = join(`${file}.ao`, "sheets", "Tilth.md");
    const text = readFileSync(sheet, "utf8");
    const sickle = "4 | Sickle | 4 | → 8\n";
    expect(text).toContain(sickle);
    writeFileSync(
      sheet,
      text.replace(sickle, `${sickle}insert 1 row after 4\nA5: Trug\nB5: 2\n`),
    );
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8").replace(/\n*$/u, "\n")}A2:C4: italic\n`);
    const saved = await savedByCommand(file);
    expect(italicA(file)).toEqual([false, true, true, true, true, false]);
    expect(saved.text).toContain(
      "italic, on A2:C5 as the file now numbers it, with the row inserted after row 4, which takes its look",
    );
  });
});
