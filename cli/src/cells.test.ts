// A cell's paragraphs keep their identity, not paired by their words alone: a cell's last paragraph taken out leaves
// the one kept before it its own indent, and saves in a file that tracks changes; rows written with no anchors are the
// table's rows, not refused as ambiguous.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A cell paragraph with its own left indent (twips) and hanging indent. */
const indented = (text: string, left: number, hanging = 0): string =>
  `<w:p><w:pPr><w:ind w:left="${left}"${hanging > 0 ? ` w:hanging="${hanging}"` : ""}/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const plainPara = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (...paras: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
const table = (...rows: string[][]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;
const ITEMS = cell(
  indented("Claims not capped:", 519, 519),
  indented("Death or personal injury", 1056, 519),
  indented("Other: fill in", 1056),
);
const lineWith = (file: string, words: string): string =>
  bodyLines(file).find((l) => l.includes(words)) ?? "";
/** The cell's last paragraph and the ¶ before it, with its anchor and look words where the line shows them. */
const LAST = / ¶ (?:\{[0-9a-z]{6}\} )?(?:\[[^\]]*\] )?Other: fill in/u;
/** The paragraph markup that holds `words`. */
const paragraphOf = (file: string, words: string): string =>
  mainXml(file)
    .split("</w:p>")
    .find((p) => p.includes(words)) ?? "";

describe("a cell's paragraphs", () => {
  it("a row line shows the anchor of each cell paragraph after the first", async () => {
    const file = wordFile(
      "Form.docx",
      `${plainPara("Terms.")}${table([cell(plainPara("Caps")), ITEMS])}`,
    );
    await runAo(["open", file], {});
    expect(lineWith(file, "Death")).toMatch(
      /Claims not capped: ¶ \{[0-9a-z]{6}\} .*Death or personal injury ¶ \{[0-9a-z]{6}\} .*Other: fill in \|$/u,
    );
  });

  it("a cell's last paragraph taken out leaves the kept paragraph its own indent, and keeps the cell's mark", async () => {
    const file = wordFile(
      "Form.docx",
      `${plainPara("Terms.")}${table([cell(plainPara("Caps")), ITEMS])}`,
    );
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace(LAST, "")));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not saved");
    expect(saved.exit).toBe(0);
    expect(mainXml(file)).not.toContain("Other: fill in");
    const kept = paragraphOf(file, "Death or personal injury");
    expect(kept).toContain('w:left="1056"');
    expect(kept).toContain('w:hanging="519"');
  });

  it("a paragraph named by its anchor keeps its own look when its words are all rewritten", async () => {
    const file = wordFile(
      "Form.docx",
      `${plainPara("Terms.")}${table([cell(plainPara("Caps")), ITEMS])}`,
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.replace(
          /(?:\[[^\]]*\] )?Claims not capped: ¶ (\{[0-9a-z]{6}\} )?(\[[^\]]*\] )?Death or personal injury/u,
          "$1$2Bodily harm",
        ),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not saved");
    expect(saved.exit).toBe(0);
    expect(mainXml(file)).not.toContain("Claims not capped");
    const rewritten = paragraphOf(file, "Bodily harm");
    expect(rewritten).toContain('w:left="1056"');
    expect(rewritten).toContain('w:hanging="519"');
  });

  it("in a file that tracks changes, a cell's last paragraph taken out is saved, its words deleted and its mark kept", async () => {
    const file = wordFile(
      "Form.docx",
      `${plainPara("Terms.")}${table([cell(plainPara("Caps")), ITEMS])}`,
    );
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) => lines.map((l) => l.replace(LAST, "")));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not saved");
    expect(saved.exit).toBe(0);
    expect(mainXml(file)).toMatch(/<w:del\b[^>]*>(?:(?!<\/w:del>).)*Other: fill in/su);
  });

  it("rows written again with no anchors in place of rows alike are the table's rows, not refused as ambiguous", async () => {
    const row = (): string[] => [cell(plainPara(" ")), cell(plainPara("Yes / No"))];
    const file = wordFile(
      "Form.docx",
      `${plainPara("List each school.")}${table([cell(plainPara("School")), cell(plainPara("Full time?"))], row(), row(), row())}${plainPara("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => (l.includes("Yes / No") ? l.replace(/^\{[0-9a-z]{6}\} /u, "") : l)),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Put the right anchor back");
    expect(saved.text).not.toContain("Not saved");
    expect(saved.exit).toBe(0);
    expect(mainXml(file).match(/Yes \/ No/gu)?.length).toBe(3);
  });
});

describe("a paragraph's indent and tab stops", () => {
  const TABBED =
    '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8640"/></w:tabs><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>Chapter one</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>4</w:t></w:r></w:p>';

  it("a line shows its own indent and tab stops in its [ ], and a cell paragraph in its own [ ]", async () => {
    const file = wordFile(
      "Book.docx",
      `${TABBED}${plainPara("Plain words.")}${table([cell(plainPara("Caps")), ITEMS])}`,
    );
    await runAo(["open", file], {});
    const line = lineWith(file, "Chapter one");
    expect(line).toContain("indent 36 pt");
    expect(line).toContain("hanging 18 pt");
    expect(line).toContain("tabs 432 pt right dotted");
    expect(lineWith(file, "Plain words")).not.toContain("indent");
    expect(lineWith(file, "Death")).toMatch(
      /\{[0-9a-z]{6}\} \[indent 52\.8 pt · hanging 25\.95 pt\] Death/u,
    );
  });

  it("indent words written on a line set its indent, and taken off give it its style's", async () => {
    const file = wordFile("Book.docx", `${TABBED}${plainPara("Plain words.")}`);
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.includes("Plain words")
          ? l.replace(/^(\{[0-9a-z]{6}\}) /u, "$1 [indent 18 pt] ")
          : l.replace(/\[[^\]]*indent[^\]]*\] /u, ""),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not saved");
    expect(saved.exit).toBe(0);
    expect(paragraphOf(file, "Plain words")).toContain('w:left="360"');
    const chapter = paragraphOf(file, "Chapter one");
    expect(chapter).not.toContain("w:ind ");
    expect(chapter).not.toContain("<w:tabs>");
  });
});
