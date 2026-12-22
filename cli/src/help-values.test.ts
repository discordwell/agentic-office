// The lines ao writes to tell a model how to set a look name no font, size or colour of their own: a model takes an
// example's values as a design. A form says where a value goes (colour RRGGBB, N pt); the file's own values show
// where the file holds them.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A colour as six hex digits. */
const HEX = /\b[0-9A-F]{6}\b/u;
/** Typefaces an example could name, none of which the files here use. */
const FACES = /\b(?:Arial|Georgia|Cambria|Helvetica|Aptos|Calibri Light)\b/u;

async function folderOf(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  return `${file}.ao`;
}
const read = (folder: string, path: string): string => readFileSync(join(folder, path), "utf8");

describe("the help ao writes", () => {
  it("in a Word file's guide and styles.md holds no colour, typeface or size to copy", async () => {
    const file = wordFile(
      "Notice.docx",
      "<w:p><w:r><w:t>The hall opens at nine on Saturdays.</w:t></w:r></w:p>",
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const guide = read(`${file}.ao`, "README.md");
    const help = read(`${file}.ao`, "styles.md").split("\n")[1] ?? "";
    expect({
      hex: HEX.test(guide),
      face: FACES.test(guide),
      size: /\d+ pt\b/u.test(guide),
    }).toEqual({
      hex: false,
      face: false,
      size: false,
    });
    expect({ hex: HEX.test(help), face: FACES.test(help), digit: /\d/u.test(help) }).toEqual({
      hex: false,
      face: false,
      digit: false,
    });
  });

  it("in a Word save's refusal of a look it cannot set holds none", async () => {
    const file = wordFile(
      "Notice.docx",
      "<w:p><w:r><w:t>The hall opens at nine on Saturdays.</w:t></w:r></w:p>",
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) => lines.map((l) => l.replace("at nine", "[at nine]{large ink}")));
    const saved = await runAo(["save", file], {});
    const said = /is not a look a save can set[^\n]*/u.exec(saved.text)?.[0] ?? "";
    expect(said).not.toBe("");
    expect({ hex: HEX.test(said), face: FACES.test(said) }).toEqual({ hex: false, face: false });
  });

  it.each([
    ["a table's unknown fact", /^\{\w+\} table /u, (l: string) => `${l} · blinking`, "is no fact a save writes"],
    ["a table's lines in no form", /^\{\w+\} table /u, (l: string) => `${l} · lines grey`, "is no form of a table's lines"],
    ["a table's style", /^\{\w+\} table /u, (l: string) => `${l} · table style "Grid"`, "table style"],
    ["a piece's colours on a table", /^\{\w+\} table /u, (l: string) => `${l} · words tx1 on accent2`, "is not a table's"],
    ["a new table's unknown fact", /^\{\w+\} title /u, (l: string) => `${l}\ntable · blinking\n  | Kite | Tails |`, "is no fact a new table's line takes"],
    ["a look in braces", /Tails up/u, (l: string) => l.replace("Tails up", "[Tails up]{colour ink}"), "take no look in { }"],
  ])("in a deck save's refusal of %s holds no colour or text size to copy", async (_, find, to, why) => {
    const table: GPiece = { kind: "table", name: "Table 2", box: box(1, 2, 6, 1.5), rows: [["Kite", "Tails"], ["Sled", "None"]] };
    const file = written("Kites.pptx", smallDeck("Kites", [{ layout: "Title Only", pieces: [titleOf("Tails up"), table] }]));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    edit(file, 1, find, to);
    const { text } = await runAo(["save", file], {});
    const said = text.split("\n").find((l) => l.includes(why)) ?? "";
    expect(said, text).not.toBe("");
    expect({ hex: HEX.test(said), size: /\btext \d+ pt\b/u.test(said) }).toEqual({ hex: false, size: false });
  });

  it("in a deck's and a workbook's guides holds no colour to copy", async () => {
    const deck = await folderOf("Talk.pptx");
    const book = await folderOf("Budget.xlsx");
    expect({
      deck: HEX.test(read(deck, "README.md")),
      book: HEX.test(read(book, "README.md")),
      format: HEX.test(read(book, "format.md")),
    }).toEqual({ deck: false, book: false, format: false });
  });
});
