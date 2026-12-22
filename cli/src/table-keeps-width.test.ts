// A page's margins changed in a save, over a Word table that does not fill the text: the width typed for it stays, as
// it does in Word; where the new text is too narrow for it, it narrows to that text and no further. One set in from the
// margin that ends at the right one ends there still. Widths typed in the same save as the page are the ones written.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** wordFile's A4 page: 595.3 pt wide, 451.3 pt of it text between its margins of 72 pt. */
const PAGE = 595.3;

const cell = (w: number, text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${w * 20}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** A table of fixed columns of these widths in points, set in from the margin by `ind`. */
function table(widths: readonly number[], ind = 0): string {
  const total = widths.reduce((a, b) => a + b, 0) * 20;
  const row = (label: string): string =>
    `<w:tr>${widths.map((w, k) => cell(w, `${label} ${k + 1}`)).join("")}</w:tr>`;
  const grid = widths.map((w) => `<w:gridCol w:w="${w * 20}"/>`).join("");
  return `<w:p><w:r><w:t>The kit</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblInd w:w="${ind * 20}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${row("Head")}${row("Cell")}</w:tbl><w:p/>`;
}

/** Its columns' widths in points, by its grid. */
const widthsOf = (file: string): number[] =>
  [
    ...mainXml(file)
      .replace(/<w:tblGridChange\b[\s\S]*?<\/w:tblGridChange>/gu, "")
      .matchAll(/<w:gridCol w:w="(\d+)"/gu),
  ].map((m) => Number(m[1]) / 20);

/** Saves a file of this body with its page's margins, and what `edit` changes besides, written anew. */
async function margins(
  body: string,
  points: number,
  flags: readonly string[] = [],
  edit: (line: string) => string = (l) => l,
): Promise<{ readonly widths: number[]; readonly text: string }> {
  const file = wordFile("Guide.docx", body);
  await runAo(["open", file], {});
  editBody(file, (ls) =>
    ls.map((l) =>
      l.includes("⟦end of the document⟧")
        ? `[A4 portrait · margins ${points} pt] ⟦end of the document⟧`
        : edit(l),
    ),
  );
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return { widths: widthsOf(file), text: saved.text };
}

for (const flags of [[], ["--track"]])
  describe(`a table under new margins${flags.length > 0 ? ", tracked" : ""}`, () => {
    it("keeps the width typed for it, a little short of the text, where the text widens", async () => {
      const { widths, text } = await margins(table([240, 200]), 60, flags);
      expect(widths).toEqual([240, 200]);
      expect(text).toContain("Saved Guide.docx: 1 change,");
      expect(text).not.toContain("widened");
    });

    it("keeps it where the narrower text still has room for it", async () => {
      const { widths, text } = await margins(table([200, 100]), 140, flags);
      expect(widths).toEqual([200, 100]);
      expect(text).not.toContain("narrowed");
    });

    it("narrows to the new text where it no longer fits", async () => {
      const { widths, text } = await margins(table([200, 120]), 150, flags);
      expect(widths.reduce((a, b) => a + b, 0)).toBeCloseTo(PAGE - 2 * 150, 1);
      expect(text).toContain("the table narrowed with the text, 320 pt → 295.3 pt");
    });
  });

it("a table set in from the margin that ends at the right one ends at the new one", async () => {
  const { widths } = await margins(table([215.3, 200], 36), 50);
  expect(widths.reduce((a, b) => a + b, 0)).toBeCloseTo(PAGE - 2 * 50 - 36, 1);
});

it("a column added with every column's width typed, in the save that changes the margins, has those widths", async () => {
  const { widths, text } = await margins(table([150, 120, 110]), 40, [], (l) =>
    l.includes("⟦table")
      ? l.replace(/widths [^·\]]*pt/u, "widths 150 pt, 100 pt, 60 pt, 80 pt")
      : l.replace(/ (Head|Cell) 3 \|$/u, " $1 3 | $1 4 |"),
  );
  expect(widths).toEqual([150, 100, 60, 80]);
  expect(text).toContain("column widths 150 pt, 100 pt, 60 pt, 80 pt");
});
