// What an insert moved is said in plain words when it moved one line: "column C is now D", "row 4 is now 5", not
// "columns C to C are now D to D"; several lines keep "rows 4 to 6 are now 5 to 7".
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Bobbins": three bobbins, their spins and twist in columns A to C. */
function bobbins(): Uint8Array {
  const s = new XSheet("Bobbins");
  s.line(1, 1, [{ v: "Bobbin" }, { v: "Spins" }, { v: "Twist" }]);
  s.line(2, 1, [{ v: "east" }, { v: 1200 }, { v: 9 }]);
  s.line(3, 1, [{ v: "west" }, { v: 1150 }, { v: 7 }]);
  s.line(4, 1, [{ v: "north" }, { v: 1230 }, { v: 11 }]);
  return writeXlsx({ title: "Bobbins", sheets: [s], names: [], date1904: false });
}

/** The receipt's "Moved with the rows and columns" lines once `lines` go in the sheet file and it is saved. */
async function moved(lines: string): Promise<string[]> {
  const file = written("Bobbins.xlsx", bobbins());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Bobbins.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${lines}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  const part = saved.text.split("Moved with the rows and columns:\n")[1] ?? "";
  return part.split("\n").filter((l) => l.startsWith("- "));
}

it("says one column moved as one column", async () => {
  const said = await moved("insert 1 column after B");
  const words = said.map(
    (l) => /: (columns? \S+ (?:to \S+ )?(?:is|are) now \S+(?: to \S+)?)/u.exec(l)?.[1],
  );
  expect(words).toEqual(["column C is now D"]);
});

it("says one row moved as one row, and several rows as a span", async () => {
  const one = await moved("insert 1 row after 3");
  const two = await moved("insert 1 row after 2");
  const words = (l: string[]): (string | undefined)[] =>
    l.map((x) => /: (rows? \d+ (?:to \d+ )?(?:is|are) now \d+(?: to \d+)?)/u.exec(x)?.[1]);
  expect({ one: words(one), two: words(two) }).toEqual({
    one: ["row 4 is now 5"],
    two: ["rows 3 to 4 are now 4 to 5"],
  });
});
