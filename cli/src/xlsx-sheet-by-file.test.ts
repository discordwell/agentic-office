// A file under sheets/ is a sheet with no line in book.md: a new one is made at the end of the tabs, a sheet's own file
// given another name renames the sheet, and a name no sheet can have is refused with one that can.
import { existsSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(at(file, path), "utf8");
const save = (file: string): Promise<{ readonly exit: number; readonly text: string }> =>
  runAo(["save", file], NO_RENDERER);

/** Two sheets, "Dinghies" with a count of crew and "Tides", which reads it. */
async function slipway(): Promise<string> {
  const boats = new XSheet("Dinghies");
  boats.line(1, 1, [{ v: "Boat" }, { v: "Crew" }]);
  boats.line(2, 1, [{ v: "Pintle" }, { v: 4 }]);
  boats.line(3, 1, [{ v: "Thole" }, { v: 6 }]);
  const tides = new XSheet("Tides");
  tides.line(1, 1, [{ v: "Crew afloat" }, { f: "SUM(Dinghies!B2:B3)", v: 10 }]);
  const file = written(
    "Slipway.xlsx",
    writeXlsx({ title: "Slipway", sheets: [boats, tides], names: [], date1904: false }),
  );
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The sheets as another copy of the file, opened anew, names them in tab order. */
async function tabs(file: string): Promise<string[]> {
  const copy = copied(file, "again.xlsx");
  await runAo(["open", copy], NO_RENDERER);
  return read(copy, "book.md").split("\n").flatMap((l) => /^\d+\. ([^·]+?)(?: · .*)?$/u.exec(l)?.[1] ?? []);
}

describe("a sheet's file with no line in book.md", () => {
  it("is a new sheet at the end of the tabs, which the receipt says", async () => {
    const file = await slipway();
    writeFileSync(at(file, "sheets/Bollards.md"), "A1: Rings\nB1: =Dinghies!B2+1\n");
    const saved = await save(file);
    expect(saved.text).toContain("- sheets/Bollards.md: sheet Bollards added at the end of the tabs");
    expect(saved.exit).toBe(0);
    expect(await tabs(file)).toEqual(["Dinghies", "Tides", "Bollards"]);
    expect(read(file, "sheets/Bollards.md")).toContain("B1: =Dinghies!B2+1 → 5");
  });

  it("is a new sheet beside a line of book.md for another, and takes its looks from format.md", async () => {
    const file = await slipway();
    writeFileSync(at(file, "book.md"), `${read(file, "book.md")}Mizzen · landscape\n`);
    writeFileSync(at(file, "sheets/Mizzen.md"), "A1: Reefed\n");
    writeFileSync(at(file, "sheets/Bollards.md"), "A1: Rings\n");
    writeFileSync(at(file, "format.md"), `${read(file, "format.md")}\n## Bollards\nA1: bold\n`);
    const saved = await save(file);
    expect(saved.exit).toBe(0);
    expect(await tabs(file)).toEqual(["Dinghies", "Tides", "Mizzen", "Bollards"]);
    expect(read(file, "format.md").split("## Bollards")[1]).toContain("bold");
  });

  it("renames the sheet whose own file it was, and every formula that names it", async () => {
    const file = await slipway();
    renameSync(at(file, "sheets/Dinghies.md"), at(file, "sheets/Cobles.md"));
    const saved = await save(file);
    expect(saved.text).toContain("- sheets/Cobles.md: sheet Dinghies renamed to Cobles, as its file was");
    expect(saved.exit).toBe(0);
    expect(await tabs(file)).toEqual(["Cobles", "Tides"]);
    expect(read(file, "sheets/Tides.md")).toContain("=SUM(Cobles!B2:B3) → 10");
  });

  it("is refused once, and kept, where no sheet can have its name", async () => {
    const file = await slipway();
    const long = "sheets/Bollards let by the month to visiting boats.md";
    writeFileSync(at(file, long), "A1: Rings\n");
    const saved = await save(file);
    expect(saved.exit).toBe(1);
    expect(saved.text.split("\n").filter((l) => l.startsWith(`- ${long}`))).toHaveLength(1);
    expect(saved.text).toContain('"Bollards let by the month to vi" can: give the file such a name');
    expect(existsSync(at(file, long))).toBe(true);
    expect(await tabs(file)).toEqual(["Dinghies", "Tides"]);
  });
});
