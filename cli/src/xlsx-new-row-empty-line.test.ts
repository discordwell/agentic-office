// A cell line under an insert line that writes nothing, `C4:`, leaves the new row's cell to what the insert puts there,
// as a row line's empty cell does: in a formula column, the column's formula. The receipt gives the line a word; it
// said nothing of it, so the line read as dropped.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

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

describe("a new row's cell line that writes nothing", () => {
  it("leaves the cell to its column's formula, and the receipt says so", async () => {
    const file = bookFile("Tilth.xlsx", [tilth()]);
    await runAo(["open", file], COMMAND_ENV);
    const sheet = join(`${file}.ao`, "sheets", "Tilth.md");
    const text = readFileSync(sheet, "utf8");
    const mattock = "3 | Mattock | 1 | → 2\n";
    expect(text).toContain(mattock);
    const lines = text.replace(mattock, `${mattock}insert 1 row after 3\nA4: Trug\nB4: 2\nC4:\n`);
    writeFileSync(sheet, lines);
    const line = lines.split("\n").indexOf("C4:") + 1;
    const saved = await savedByCommand(file);
    expect(saved.text).toContain(
      `sheets/Tilth.md line ${line}, C4:, writes nothing: the new row's C4 holds what the insert puts there, its column's formula where the column holds one`,
    );
    expect(readFileSync(sheet, "utf8")).toContain("4 | Trug | 2 | → 4\n");
  });
});
