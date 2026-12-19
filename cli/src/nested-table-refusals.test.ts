// A table in a cell is shown twice, as ⟦table⟧ in its cell and as its lines under its row: a save takes both away
// together, or the row that holds it with them, and refuses an edit that leaves the two saying different things, the
// file as it was. A save cannot make a table in a cell yet, and says what to write.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { bytesOf, nestedTables, rota, ROTA } from "./testing/nested.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const rows = (xml: string): number => xml.match(/<w:tr>|<w:tr /gu)?.length ?? 0;
const words = (xml: string): string => xml.replace(/<[^>]+>/gu, "");
/** The indented lines of the first table in a cell: its ⟦table · …⟧ line and its three rows. */
const firstLines = (ls: readonly string[]): string[] => {
  const at = ls.findIndex((l) => /^\{[0-9a-z]{6}\} {4}/u.test(l));
  return at < 0 ? [] : ls.slice(at, at + 4);
};
const without =
  (gone: readonly string[]) =>
  (ls: string[]): string[] =>
    ls.filter((l) => !gone.includes(l));
/** The row line holding both plots' tables, with this cell part taken out. */
const outOfRow = (part: string) => (ls: string[]) =>
  ls.map((l) => (l.includes("Gloves are in the shed.") ? l.replace(part, "") : l));

async function refused(file: string, edit: (ls: string[]) => string[]): Promise<string> {
  const before = bytesOf(file);
  await runAo(["open", file], {});
  editBody(file, edit);
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  expect(bytesOf(file).equals(before)).toBe(true);
  return saved.text;
}

describe("a table in a cell, shown twice", () => {
  it("its ⟦table⟧ taken out of the cell with its lines kept is refused: put it back or delete the lines too", async () => {
    const file = rota("Rota.docx", ROTA);
    const said = await refused(file, outOfRow("⟦table⟧ ¶ "));
    expect(said).toContain("Cell 1 shows the table of {");
    expect(said).toContain("put ⟦table⟧ back, or delete the table's lines too to delete it.");
  });

  it("its lines deleted with its ⟦table⟧ kept are refused: take ⟦table⟧ out too or put the lines back", async () => {
    const file = rota("Rota.docx", ROTA);
    await runAo(["open", file], {});
    const gone = firstLines(bodyLines(file));
    const said = await refused(file, without(gone));
    expect(gone).toHaveLength(4);
    expect(said).toMatch(/The ⟦table⟧ in cell 1 of line \d+ shows the table of \{[0-9a-z]{6}\}/u);
    expect(said).toContain("take it out of the cell too to delete the table, or put the table's lines back.");
  });

  for (const track of [false, true])
    it(`its ⟦table⟧ and its lines deleted together delete it, the cell keeping its paragraph${track ? ", tracked" : ""}`, async () => {
      const file = rota("Rota.docx", ROTA);
      const [mine, other] = nestedTables(file);
      await runAo(["open", file], {});
      const gone = firstLines(bodyLines(file));
      editBody(file, (ls) => outOfRow("⟦table⟧ ¶ ")(without(gone)(ls)));
      const saved = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(gone).toHaveLength(4);
      expect(saved.exit).toBe(0);
      const after = nestedTables(file);
      expect(after.at(-1)).toBe(other);
      if (track) {
        expect(after).toHaveLength(2);
        expect(after[0]?.match(/<w:trPr><w:del\b/gu)?.length).toBe(rows(mine ?? ""));
      } else expect(after).toHaveLength(1);
      expect(words(mainXml(file))).toContain("Gloves are in the shed.");
      const lines = bodyLines(file);
      expect(lines.some((l) => l.includes("Saturday"))).toBe(track);
      expect(lines.some((l) => /^\{[0-9a-z]{6}\} \| Gloves are in the shed\. \|/u.test(l))).toBe(true);
    });

  it("the row holding the tables deleted with their lines deletes them with it", async () => {
    const file = rota("Rota.docx", ROTA);
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Gloves are in the shed."));
      return [...ls.slice(0, at), ...ls.slice(at + 9)];
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain('deleted "Gloves are in the shed. | Ask before you water."');
    expect(nestedTables(file)).toEqual([]);
    expect(rows(mainXml(file))).toBe(1);
    expect(words(mainXml(file))).not.toContain("Gloves");
  });

  it("the row holding the tables deleted with their lines kept is refused: delete them with it or put it back", async () => {
    const file = rota("Rota.docx", ROTA);
    const said = await refused(file, (ls) => ls.filter((l) => !l.includes("Gloves are in the shed.")));
    expect(said).toContain("This row's cell 1 holds the table of {");
    expect(said).toContain("delete its lines with the row to delete both, or put the row back.");
  });
});

describe("what a save cannot do yet in a table in a cell", () => {
  it("a row of the table given a fourth cell is refused, with the row to write instead indented as it was", async () => {
    const file = rota("Rota.docx", ROTA);
    const said = await refused(file, (ls) =>
      ls.map((l) => (l.endsWith("| Tuesday | Beds | 9 to 12 |") ? `${l} Rakes |` : l)),
    );
    expect(said).toContain("This row has 4 cells and had 3.");
    expect(said).toMatch(/write instead: \{[0-9a-z]{6}\} {5}\| Tuesday \| Beds \| 9 to 12 \|/u);
  });

  for (const [what, edit] of [
    ["added before", (l: string) => l.replace(/^(\{[0-9a-z]{6}\} )\| /u, "$1| Zone | ")],
    ["deleted after", (l: string) => l.replace(/ \| [^|]*\|$/u, " |")],
  ] as const)
    it(`a column ${what} the cells holding tables is refused, with the row to write instead`, async () => {
      const file = rota("Rota.docx", ROTA);
      const said = await refused(file, (ls) => ls.map((l) => (/^\{[0-9a-z]{6}\} \| /u.test(l) ? edit(l) : l)));
      expect(said).toContain(
        "This row's cells hold tables with lines of their own, so a save cannot add or delete a column of this table yet: write the row as it was.",
      );
      expect(said).toMatch(/write instead: \{[0-9a-z]{6}\} \| ⟦table⟧ ¶ \{[0-9a-z]{6}\} Gloves are in the shed\. \|/u);
    });

  it("⟦table⟧ typed in a cell with rows indented under its row is refused: a save cannot make a table in a cell", async () => {
    const file = rota("Rota.docx", ROTA);
    const said = await refused(file, (ls) =>
      inserted("| Plot A ¶ ⟦table⟧ |", "    | Monday | Weeding |")(
        ls.map((l) => l.replace("| Plot A |", "| Plot A ¶ ⟦table⟧ |")),
      ),
    );
    expect(said).toContain("A save cannot make a table in a cell yet: write its words as the cell's lines, ¶ between");
    expect(said).toMatch(/^- body\.md line 3: [\s\S]*^- body\.md line 4: /mu);
  });

  it("an indented row under a paragraph is refused as a table in a cell", async () => {
    const file = rota("Rota.docx", ROTA);
    const said = await refused(file, inserted("Each plot keeps its own days.", "    | Monday | Weeding |"));
    expect(said).toContain("body.md line 2: A save cannot make a table in a cell yet");
  });

  it("a new line between a row and its tables' lines is refused: write it after those lines", async () => {
    const file = rota("Rota.docx", ROTA);
    const said = await refused(file, inserted("Gloves are in the shed.", "| Plot C | Plot D |"));
    expect(said).toContain(
      "This new line would stand between a row and the lines of the tables in its cells: write it after those lines.",
    );
  });
});
