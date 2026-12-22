// A new note's [^N] typed after words of a table's cell, its words in notes.md, is written there as after a body line's
// words: in a row the table has, a new row, a paragraph the save makes in a cell, a new table and a table that gains or
// loses a column, directly or as Word records an inserted note.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (words: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:tc>`;
const table = (...rows: string[][]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
const store = (): string =>
  wordFile(
    "Seed store.docx",
    `<w:p><w:r><w:t>What the store holds.</w:t></w:r></w:p>${table(["Seed", "Sacks", "Bin"], ["Barley", "14", "North"], ["Clover", "3", "South"])}<w:p><w:r><w:t>Ask Maud for the key.</w:t></w:r></w:p>`,
  );

/** Each table row of the saved body, its cells' words with a note's mark as its words in the notes part. */
function rows(file: string): string[] {
  const notes = partText(file, "word/footnotes.xml");
  const said = (id: string): string =>
    [...(new RegExp(`<w:footnote w:id="${id}"[^>]*>([\\s\\S]*?)</w:footnote>`, "u").exec(notes)?.[1] ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("").trim();
  const words = (xml: string): string =>
    [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<|<w:footnoteReference w:id="(\d+)"/gu)]
      .map((m) => (m[2] === undefined ? m[1] : `(${said(m[2])})`))
      .join("");
  return [...mainXml(file).matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/gu)].map((r) =>
    [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)]
      .map((c) => [...c[0].matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((p) => words(p[0])).join("/"))
      .join(" | "),
  );
}

/** The store's rows and what the save says, once the edit and the notes' words are saved. */
async function save(edit: (line: string) => string, notes: string[], tracked: boolean) {
  const file = store();
  expect((await runAo(["open", file, ...(tracked ? ["--track"] : [])], {})).exit).toBe(0);
  editBody(file, (lines) => lines.flatMap((l) => edit(l).split("\n")));
  writeFileSync(join(`${file}.ao`, "notes.md"), `${notes.join("\n")}\n`);
  const { exit, text } = await runAo(["save", file], {});
  return { exit, text, rows: rows(file), xml: mainXml(file) };
}

const after =
  (words: string, mark: string) =>
  (line: string): string =>
    line.startsWith("{") || line.startsWith("|") ? line.replace(words, words + mark) : line;

for (const tracked of [false, true])
  describe(`a new note in a table's cell${tracked ? ", tracked" : ""}`, () => {
    it("is written after the words of a row the table has", async () => {
      const saved = await save(after("14", "[^1]"), ["[^1]: Two are damp."], tracked);
      expect(saved.rows).toEqual(["Seed | Sacks | Bin", "Barley | 14(Two are damp.) | North", "Clover | 3 | South"]);
      expect(saved.text).toContain('footnote added after "14": "Two are damp."');
      expect(/<w:ins [^>]*>(?:(?!<\/w:ins>)[\s\S])*footnoteReference/u.test(saved.xml)).toBe(tracked);
    });

    it("is written with the row's other edits, two cells of it at once", async () => {
      const edit = (l: string): string => l.replace("Barley", "Winter barley[^1]").replace("North", "North[^2]");
      const saved = await save(edit, ["[^1]: Sown in October.", "[^2]: By the door."], tracked);
      expect(saved.exit).toBe(0);
      const typed = "(Sown in October.) | 14 | North(By the door.)";
      expect(saved.rows[1]?.endsWith(typed)).toBe(true);
    });

    it("is written in a new row and names its line", async () => {
      const row = (l: string): string => (l.includes("Clover") ? `${l}\n| Vetch | 6[^1] | North[^2] |` : l);
      const saved = await save(row, ["[^1]: Counted in March.", "[^2]: Behind the barley."], tracked);
      expect(saved.rows[3]).toBe("Vetch | 6(Counted in March.) | North(Behind the barley.)");
      expect(saved.text).toContain('footnote added after "6": "Counted in March."');
    });

    it("is written in a paragraph the save makes in a cell", async () => {
      const saved = await save(after("South", "¶Under the loft[^1]"), ["[^1]: Mind the step."], tracked);
      expect(saved.rows[2]).toBe("Clover | 3 | South/Under the loft(Mind the step.)");
    });

    it("is written in a new table", async () => {
      const typed = (l: string): string =>
        l.includes("Ask Maud") ? `${l}\n⟦table⟧\n| Key | Holder |\n| Loft | Ives[^1] |` : l;
      const saved = await save(typed, ["[^1]: Away in May."], tracked);
      expect(saved.rows.slice(3)).toEqual(["Key | Holder", "Loft | Ives(Away in May.)"]);
      expect(saved.text).toContain('footnote added after "Ives": "Away in May."');
    });

    it("is written in a cell beside a new column, and waits in the new column's own cells", async () => {
      const wider = (marks: string[]) => {
        const cells = ["Weighed", "May", "June"];
        let k = 0;
        return (l: string): string => (l.includes("|") ? l.replace(/ \|$/u, ` | ${cells[k]}${marks[k++] ?? ""} |`) : l);
      };
      const add = wider([]);
      const saved = await save((l) => add(after("14", "[^1]")(l)), ["[^1]: Two are damp."], tracked);
      expect(saved.rows[1]).toBe("Barley | 14(Two are damp.) | North | May");
      const held = await save(wider(["", "[^1]"]), ["[^1]: Two are damp."], tracked);
      expect(held.text).toContain("A new column's cell takes a new note once the column is saved");
    });

    it("is written in a table that loses a column", async () => {
      const less = (l: string): string => after("North", "[^1]")(l).replace(/ \| (?:Sacks|14|3) \|/u, " |");
      const saved = await save(less, ["[^1]: By the door."], tracked);
      expect(saved.exit).toBe(0);
      expect(saved.rows[1]?.endsWith("North(By the door.)")).toBe(true);
    });
  });

it("a mark alone in a cell stays with an edit beside it, and a new one is asked for after words", async () => {
  const lone = cell("X").replace("<w:t>X</w:t>", '<w:footnoteReference w:id="1"/>');
  const body = `${table(["Seed", "Sacks", "Bin"], ["Barley", "X", "North"]).replace(cell("X"), lone)}<w:p/>`;
  const file = wordFileWithNotes("Seed store.docx", body, ["Not counted yet."]);
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => l.replace("North", "South")));
  const kept = await runAo(["save", file], {});
  expect(kept.exit, kept.text).toBe(0);
  expect(rows(file)[1]).toMatch(/^Barley \| \(.*\) \| South$/u);
  const typed = await save((l) => l.replace("| 14 |", "| [^1] |"), ["[^1]: Not counted yet."], false);
  expect(typed.text).toContain("A note's [^N] goes right after the words it is on, not at a line's start.");
  expect(typed.text).not.toContain("paragraph style");
});
