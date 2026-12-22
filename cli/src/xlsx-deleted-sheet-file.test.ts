// A sheet deleted on book.md in a save that leaves some line unwritten: the folder laid out again has no file for the
// deleted sheet, though the agent changed that file too, so no later save names its lines as refused. Where the sheet
// cannot be deleted, the lines typed for it are named and stay, and go in once book.md holds the sheet again.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(at(file, path), "utf8");

/** Lintel.xlsx: sheet Lintel with a count, sheet Mullion with a count and its double. */
function book(): string {
  const lintel = new XSheet("Lintel");
  lintel.line(1, 1, [{ v: "span" }, { v: 5 }]);
  const mullion = new XSheet("Mullion");
  mullion.line(1, 1, [{ v: "bays" }, { v: 7 }, { f: "B1*2", v: 14 }]);
  return bookFile("Lintel.xlsx", [lintel, mullion]);
}

describe("a sheet deleted while another line of the save is not written", () => {
  it("leaves no file of its own in the folder, and the next save does not name it", async () => {
    const file = book();
    await runAo(["open", file], NO_RENDERER);
    const listed = read(file, "book.md");
    expect(listed).toMatch(/^2\. Mullion\b.*$/mu);
    writeFileSync(at(file, "book.md"), listed.replace(/^2\. Mullion\b.*\n/mu, ""));
    writeFileSync(at(file, "sheets/Mullion.md"), read(file, "sheets/Mullion.md").replace("B1: 7", "B1: 8"));
    writeFileSync(at(file, "sheets/Lintel.md"), `${read(file, "sheets/Lintel.md")}C1: =SUMM(B1)\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toContain("Mullion deleted");
    expect(saved.text).toMatch(/Kept as you wrote them, to fix: sheets\/Lintel\.md\./u);
    expect(existsSync(at(file, "sheets/Mullion.md"))).toBe(false);
    writeFileSync(at(file, "sheets/Lintel.md"), read(file, "sheets/Lintel.md").replace("C1: =SUMM(B1)", "C1: =SUM(B1)"));
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.text).not.toContain("Mullion");
    expect(again.text).not.toContain("Not written");
    expect(again.exit).toBe(0);
  });
});

describe("a sheet that cannot be deleted, lines typed for it in the same save", () => {
  /** The book saved with Mullion taken out of book.md, a formula of Lintel that reads it, and `more` done besides. */
  async function refused(more: (file: string) => void) {
    const file = book();
    await runAo(["open", file], NO_RENDERER);
    const listed = read(file, "book.md");
    writeFileSync(at(file, "book.md"), listed.replace(/^2\. Mullion\b.*\n/mu, ""));
    writeFileSync(at(file, "sheets/Lintel.md"), `${read(file, "sheets/Lintel.md")}C1: =Mullion!B1\n`);
    more(file);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("2. Mullion removed: not written, since formulas read the cells it would delete");
    return { file, listed, text: saved.text };
  }
  const look = (file: string): void =>
    writeFileSync(at(file, "format.md"), read(file, "format.md").replace("## Mullion\n", "## Mullion\nA1: italic\n"));

  it("names them as not read, keeps them, and writes them once the sheet's line is back", async () => {
    const { file, listed, text } = await refused((f) => {
      writeFileSync(at(f, "sheets/Mullion.md"), read(f, "sheets/Mullion.md").replace("B1: 7", "B1: 8"));
      look(f);
    });
    expect(text).toMatch(/^- sheets\/Mullion\.md: the lines you changed for it: none is written, .* put the line of Mullion back in book\.md/mu);
    expect(read(file, "sheets/Mullion.md")).toContain("B1: 8");
    expect(read(file, "format.md")).toMatch(/## Mullion\nA1: italic/u);
    writeFileSync(at(file, "book.md"), listed);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit, again.text).toBe(0);
    expect(read(file, "sheets/Lintel.md")).toMatch(/^C1: =Mullion!B1 → 8$/mu);
    expect(read(file, "format.md")).toMatch(/## Mullion\nA1: italic/u);
  });

  it("says nothing of lines where none was typed", async () => {
    const { text } = await refused(() => {});
    expect(text).not.toContain("the lines you changed for it");
  });
});
