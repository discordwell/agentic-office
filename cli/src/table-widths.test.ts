// A table's column widths on its line, which the folder shows and a save writes.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string, twips: number): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${twips}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** A table of a 3000 and a 2000 twip column: 150 pt and 100 pt. */
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("School or department name", 3000)}${cell("Start date", 2000)}</w:tr></w:tbl>`;
const PARA = "<w:p><w:r><w:t>List each school where you taught.</w:t></w:r></w:p>";

const tableLine = (file: string): string => bodyLines(file).find((l) => l.includes("⟦table")) ?? "";
const gridOf = (file: string): string[] =>
  [
    ...mainXml(file)
      .replace(/<w:tblGridChange\b[\s\S]*?<\/w:tblGridChange>/gu, "")
      .matchAll(/<w:gridCol w:w="(\d+)"\/>/gu),
  ].map((m) => m[1] ?? "");

describe("a table's column widths", () => {
  it("show on its line, and a width written there is set with the other kept", async () => {
    const file = wordFile("Form.docx", `${PARA}${TABLE}<w:p/>`);
    await runAo(["open", file], {});
    expect(tableLine(file)).toContain("widths 150 pt, 100 pt");
    editBody(file, (ls) =>
      ls.map((l) => l.replace("widths 150 pt, 100 pt", "widths 150 pt, 180 pt")),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).toContain("column widths kept, 180 pt");
    expect(gridOf(file)).toEqual(["3000", "3600"]);
    expect(tableLine(file)).toContain("widths 150 pt, 180 pt");
  });

  it("written as the line shows them change nothing", async () => {
    const file = wordFile("Form.docx", `${PARA}${TABLE}<w:p/>`);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("List each", "List every")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("column widths");
    expect(gridOf(file)).toEqual(["3000", "2000"]);
  });
});
