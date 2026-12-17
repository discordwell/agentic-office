// A save keeps a table's last two rows together only where it makes the table or adds a row to it: a save that
// changes a cell's words, the widths or one row's look, or deletes a row, leaves the table's keeps as the file had
// them, and its receipt says no keep.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const KITES = ["Box kite", "Delta", "Sled", "Diamond", "Parafoil", "Rokkaku"];

/** A kite club's shelves: a header row and six kites, none kept with the next, then a closing line. */
function kiteClub(): string {
  const rows = [["Kite", "Shelf"], ...KITES.map((k, i) => [k, `Shelf ${i + 1}`])];
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
  return wordFile(
    "Kite club.docx",
    [
      para("Kite club", "Heading1"),
      para("Kites are lent from the hut."),
      table,
      para("Kites go back by dusk."),
    ].join(""),
  );
}

/** Whether each row of the saved file's table keeps with the next: every paragraph of the row does. */
function keeps(file: string): boolean[] {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => {
    const paras = [...m[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)];
    return paras.length > 0 && paras.every((p) => p[0].includes("<w:keepNext/>"));
  });
}

const EDITS: readonly (readonly [string, (lines: string[]) => string[], number])[] = [
  ["changes a cell's words", (ls) => ls.map((l) => l.replace("| Shelf 6 |", "| Shelf 9 |")), 7],
  [
    "changes the widths",
    (ls) =>
      ls.map((l) =>
        l.includes("⟦table") ? l.replace(/\[widths [^\]]*\]/u, "[widths 200 pt, 100 pt]") : l,
      ),
    7,
  ],
  [
    "changes one row's look",
    (ls) => ls.map((l) => l.replace("| Delta |", "| [shaded FFF2CC] Delta |")),
    7,
  ],
  ["deletes a row", (ls) => ls.filter((l) => !l.includes("| Diamond |")), 6],
];

describe("a save that adds no row to a table", () => {
  it.each(EDITS)(
    "leaves the table's keeps as the file had them where it %s, and says no keep",
    async (_, edit, rows) => {
      const file = kiteClub();
      expect((await runAo(["open", file], {})).exit).toBe(0);
      const before = mainXml(file);
      editBody(file, edit);
      const saved = await runAo(["save", file], {});
      expect({
        exit: saved.exit,
        written: mainXml(file) !== before,
        keeps: keeps(file),
        said: saved.text.split("\n").filter((l) => l.includes("last two rows")),
      }).toEqual({
        exit: 0,
        written: true,
        keeps: Array.from({ length: rows }, () => false),
        said: [],
      });
    },
  );
});
