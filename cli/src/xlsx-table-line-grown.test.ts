// A table's format.md line grown in the save that adds rows after its last row: the rows grow the table, so the line
// asks for the table the save makes already and holds, with no refusal; a line grown past those rows, or naming
// another table, is still refused, as a table never crosses another.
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
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const append = (file: string, path: string, lines: readonly string[]): void =>
  writeFileSync(at(file, path), `${readFileSync(at(file, path), "utf8").trimEnd()}\n${lines.join("\n")}\n`);

/** Winder.xlsx with the table Spools on A1:C4, saved and laid out again. */
async function spools(): Promise<string> {
  const file = bookFile("Winder.xlsx", [new XSheet("Winder")]);
  await runAo(["open", file], NO_RENDERER);
  append(file, "sheets/Winder.md", [
    "A1: Skein",
    "B1: Reels",
    "C1: Twist",
    "A2: Flax",
    "B2: 4",
    "C2: S",
    "A3: Hemp",
    "B3: 7",
    "C3: Z",
    "A4: Jute",
    "B4: 2",
    "C4: S",
  ]);
  append(file, "format.md", ["A1:C4: table Spools"]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return file;
}

/** Two rows added after the table's last row, and its line's range changed from A1:C4 to `range`. */
function grown(file: string, line: string): void {
  append(file, "sheets/Winder.md", ["+ | Ramie | 5 | Z", "+ | Sisal | 3 | S"]);
  const looks = readFileSync(at(file, "format.md"), "utf8");
  expect(looks).toMatch(/^A1:C4: table Spools$/mu);
  writeFileSync(at(file, "format.md"), looks.replace(/^A1:C4: table Spools$/mu, line));
}

function tablesIn(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.flatMap((s) =>
    s.tables.map((t) => `${t.name} ${t.range.top}:${t.range.bottom}`),
  );
}

describe("a table's line grown with the rows the same save adds after it", () => {
  it("holds: the rows grow the table to the line's range, and nothing is refused", async () => {
    const file = await spools();
    grown(file, "A1:C6: table Spools");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, tables: tablesIn(file) }).toEqual({
      exit: 0,
      tables: ["Spools 1:6"],
    });
    expect(saved.text).not.toMatch(/Not written|cannot be a table|crosses/u);
    expect(saved.text).toMatch(
      /^- format\.md line \d+: table Spools: no change, the table is on A1:C6 already$/mu,
    );
    expect(readFileSync(at(file, "format.md"), "utf8")).toMatch(/^A1:C6: table Spools$/mu);
  });

  it("holds when the line names the table by its range alone", async () => {
    const file = await spools();
    grown(file, "A1:C6: table");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, tables: tablesIn(file) }).toEqual({
      exit: 0,
      tables: ["Spools 1:6"],
    });
    expect(saved.text).not.toMatch(/Not written/u);
  });

  it("grows the table as before when the line is left as it was", async () => {
    const file = await spools();
    append(file, "sheets/Winder.md", ["+ | Ramie | 5 | Z", "+ | Sisal | 3 | S"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, tables: tablesIn(file) }).toEqual({
      exit: 0,
      tables: ["Spools 1:6"],
    });
  });

  it("refuses a line grown past the added rows, which would cross the grown table", async () => {
    const file = await spools();
    grown(file, "A1:C7: table Spools");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/A1:C7 cannot be a table: it crosses the table "Spools" at A1:C6/u);
    expect(tablesIn(file)).toEqual(["Spools 1:6"]);
  });

  it("refuses the grown range under another table's name", async () => {
    const file = await spools();
    grown(file, "A1:C6: table Bobbins");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/A1:C6 cannot be a table: it crosses the table "Spools" at A1:C6/u);
  });
});
