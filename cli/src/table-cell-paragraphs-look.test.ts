// A new table is a table of the document's whatever its cells hold: one cell of two paragraphs, or of a list, under a
// row of labels takes nothing from its lines, shaded first row, widths and face. Blocks side by side in one row, and
// rows of headings, still lay out lines with none of that.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string, look = ""): string =>
  `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr>${look}<w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const SIDES = ["top", "left", "bottom", "right", "insideH", "insideV"];
const row = (cells: readonly string[], head: boolean): string =>
  `<w:tr>${head ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${cells
    .map(
      (c) =>
        `<w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/>${head ? '<w:shd w:val="clear" w:color="auto" w:fill="E2EFD9"/>' : ""}</w:tcPr>${para(c, head ? "<w:b/>" : "")}</w:tc>`,
    )
    .join("")}</w:tr>`;
const OVENS = `<w:tbl><w:tblPr><w:tblW w:w="7800" w:type="dxa"/><w:tblBorders>${SIDES.map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="70AD47"/>`).join("")}</w:tblBorders></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2600"/>'.repeat(3)}</w:tblGrid>${row(["Oven", "Shelf", "Loaves"], true)}${row(["North", "Upper", "420"], false)}</w:tbl>`;

/** The last table of the file once these lines are added at its end, and what the save said. */
async function added(lines: readonly string[], flags: readonly string[] = []) {
  const file = wordFile("Bakery.docx", `${para("The ovens in use.")}${OVENS}${para("What is still open:")}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) => (l.includes("⟦end of the") ? [...lines, l] : [l])),
  );
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const all = [...mainXml(file, "/word/document.xml").matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)];
  expect(all).toHaveLength(2);
  return { table: all.at(-1)?.[0] ?? "", text: out.text };
}
const HEAD = "| No. | Shelf | Question |";
const LAST = "| 2 | Lower | When does it close? |";
/** The look of OVENS: its green lines, its shaded first row that repeats, and its 9 pt words. */
function expectOvens(table: string): void {
  expect(table.match(/w:color="70AD47"/gu)).toHaveLength(6);
  expect(table).toContain("<w:tblHeader/>");
  expect(table.match(/w:fill="E2EFD9"/gu)).toHaveLength(3);
  for (const run of table.match(/<w:r>[\s\S]*?<\/w:r>/gu) ?? []) expect(run).toContain('<w:sz w:val="18"/>');
}

describe("a new table looks like the document's", () => {
  for (const flags of [[], ["--track"]])
    it(`with a cell of two paragraphs under its labels${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const { table, text } = await added(
        [HEAD, "| 1 | Upper | Who cleans the oven? ¶ And who pays? |", LAST],
        flags,
      );
      expectOvens(table);
      expect(table).toMatch(/Who cleans the oven\?[\s\S]*<\/w:p>[\s\S]*And who pays\?/u);
      expect(text).not.toContain("lays out lines");
    });
  it("with a list in a cell under its labels", async () => {
    const { table } = await added([HEAD, "| 1 | Upper | - Who cleans it? ¶ - Who pays? |", LAST]);
    expectOvens(table);
    expect(table.match(/<w:numPr>/gu)).toHaveLength(2);
  });
  it("with a label of two paragraphs, and with [header row] on its line", async () => {
    expectOvens((await added(["| No. | Shelf | Question ¶ (one a row) |", LAST])).table);
    expectOvens(
      (await added(["[header row] ⟦table⟧", HEAD, "| 1 | Upper | Who cleans it? ¶ Who pays? |"])).table,
    );
  });
});

describe("a new table still lays out lines, with no look of the document's tables,", () => {
  it.each([
    ["in one row of blocks side by side", ["| For the bakery ¶ Name: | For the owner ¶ Name: |"]],
    ["in rows of headings", ["| ## Hours | ## Stunden |", "| We open at six. | Offen ab sechs. |"]],
    ["where its line asks for no lines", ["[no lines] ⟦table⟧", "| Call ¶ Write | By six |", "| Ask | By nine |"]],
  ])("%s", async (_what, lines) => {
    const { table, text } = await added(lines);
    expect(table).not.toContain("70AD47");
    expect(table).not.toContain("<w:tblHeader/>");
    expect(text).toContain("lays out lines");
  });
});
