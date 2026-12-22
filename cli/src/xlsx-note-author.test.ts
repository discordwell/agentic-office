// A new note's line may name who it is by, `note on D4 by Wenna Skarrow: ...`, and the note is saved under that name, on a
// sheet the save adds, on one the workbook had and on a row the save inserts; the name was left out without a word.
// Read from the saved file, whose authors Excel shows beside the note.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

function gates(): XSheet {
  const s = new XSheet("Gates");
  s.line(1, 1, [{ v: "Gate" }, { v: "Turns" }]);
  ["Upper", "Middle", "Lower"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 12 - k }]));
  return s;
}

async function opened(): Promise<{ readonly file: string; readonly at: (path: string) => string }> {
  const file = bookFile("Gates.xlsx", [gates()]);
  await runAo(["open", file, "--author", "Petra Quill"], NO_RENDERER);
  return { file, at: (path) => join(`${file}.ao`, path) };
}

const add = (path: string, lines: string): void =>
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines}\n`);

/** Each note of the saved file: its sheet, cell and author. */
function authors(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.flatMap((s) =>
    s.notes.map((n) => `${s.name} ${String.fromCharCode(64 + n.at.col)}${n.at.row} ${n.author}`).toSorted(),
  );
}

describe("a new note's author", () => {
  it("is the one its line names, on an old sheet, an inserted row and a new sheet", async () => {
    const { file, at } = await opened();
    add(at("book.md"), "Log");
    writeFileSync(at("sheets/Log.md"), "A1: Day\n  note on A1 by Wenna Skarrow: From the paper log.\nB1: Gate\n  note on B1: Its name.\n");
    add(at("sheets/Gates.md"), "  note on B2 by Wenna Skarrow: Counted twice.\n  note on B3: Counted once.\n+ | Spill | 4\n  note on B5 by Tove Aas: New in May.");
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(exit, text).toBe(0);
    const own = authors(file).find((a) => a.startsWith("Gates B3 "))?.slice("Gates B3 ".length) ?? "";
    expect(own).not.toMatch(/Skarrow|Aas/u);
    expect(authors(file)).toEqual([
      "Gates B2 Wenna Skarrow",
      `Gates B3 ${own}`,
      "Gates B5 Tove Aas",
      "Log A1 Wenna Skarrow",
      `Log B1 ${own}`,
    ]);
    expect(text).toContain("note on B2 added, by Wenna Skarrow");
  });

  it("is said of each note whose line names nobody, with how it is signed as a person's where it is ao's own", async () => {
    const { file, at } = await opened();
    const lines = "  note on B3: Counted once.\n  note on B4 by Tove Aas: New in May.\n+ | Spill | 4\n  note on B5: Dry since June.";
    writeFileSync(at("sheets/Gates.md"), readFileSync(at("sheets/Gates.md"), "utf8").replace(/^2 \|/mu, "insert 1 row after 1\n2 |"));
    add(at("sheets/Gates.md"), lines);
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(exit, text).toBe(0);
    expect(text).toContain("note on B3 added, by Petra Quill");
    expect(text).toContain("note on B4 added, by Tove Aas");
    expect(text).toContain("note on B5 added, by Petra Quill");
    expect(text).not.toContain("names nobody");
  });

  it("is ao's own where neither the line nor --author names one, and the receipt says how to sign as a person", async () => {
    const file = bookFile("Gates.xlsx", [gates()]);
    await runAo(["open", file], NO_RENDERER);
    const path = join(`${file}.ao`, "sheets/Gates.md");
    add(path, "  note on B2: Counted twice.\n  note on B3 by Tove Aas: Counted once.");
    const one = await runAo(["save", file], NO_RENDERER);
    expect(one.text).toContain("note on B2 added, by Agent");
    expect(one.text).toContain('- the new note on B2 is signed "Agent", as its line names nobody');
    expect(one.text).toContain('add it again as `note on B2 by <name>: ...`; a save\'s --author "<name>" signs every new note');

    const signed = readFileSync(path, "utf8").replace(/^ {2}note on B2 by Agent: .*\n/mu, "");
    writeFileSync(path, signed);
    await runAo(["save", file], NO_RENDERER);
    add(path, "  note on B2 by Petra Quill: Counted twice.");
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.text).not.toContain("Agent");
    expect(authors(file)).toEqual(["Gates B2 Petra Quill", "Gates B3 Tove Aas"]);
  });

  it("stays on a note whose words change, and the receipt says so where the line names another", async () => {
    const { file, at } = await opened();
    add(at("sheets/Gates.md"), "  note on B2 by Wenna Skarrow: Counted twice.");
    await runAo(["save", file], NO_RENDERER);
    const path = at("sheets/Gates.md");
    writeFileSync(path, readFileSync(path, "utf8").replace("by Wenna Skarrow: Counted twice.", "by Tove Aas: Counted again."));
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(authors(file)).toEqual(["Gates B2 Wenna Skarrow"]);
    expect(text).toMatch(/note on B2 by Tove Aas: a note keeps the name of who wrote it \(Wenna Skarrow\)/u);
  });

  it("with a colon in the name stands in quotes, and other saves of the sheet leave the note's words alone", async () => {
    const { file, at } = await opened();
    const path = at("sheets/Gates.md");
    add(path, '  note on B2 by "Tove Aas: Lock office": Counted twice.');
    for (const turns of ["14", "15"]) {
      writeFileSync(path, readFileSync(path, "utf8").replace(/^B4: .*$/mu, `B4: ${turns}`).replace(/^4 \| Lower \| .*$/mu, `4 | Lower | ${turns}`));
      const { text, exit } = await runAo(["save", file], NO_RENDERER);
      expect(exit, text).toBe(0);
      expect(authors(file)).toEqual(["Gates B2 Tove Aas: Lock office"]);
      expect(readFileSync(path, "utf8")).toContain('  note on B2 by "Tove Aas: Lock office": Counted twice.\n');
    }
  });
});
