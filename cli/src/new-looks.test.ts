// New content takes its neighbours' look: a new line in a converted file takes the font every line beside it carries,
// not its style's; a new line takes no spacing from empty paragraphs; a new table takes the font of the text around
// it, not the default; and a new row's figures are bold between bold rows.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const face = (font: string, half: number, more = ""): string =>
  `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>${more}<w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr>`;
const faced = (text: string, font: string, half: number, more = ""): string =>
  `<w:p><w:r>${face(font, half, more)}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const paragraphOf = (file: string, words: string): string =>
  mainXml(file)
    .split("</w:p>")
    .find((p) => p.includes(words)) ?? "";
const cell = (text: string, more = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${faced(text, "Arial", 20, more)}</w:tc>`;
const table = (...rows: string[][]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;

describe("new content's look", () => {
  it("a new line takes the face its neighbours carry, and the receipt names it", async () => {
    const lines = [
      "Section 4.2. Number and term.",
      "The Board shall have seven Directors.",
      "Section 4.3.",
    ];
    const file = wordFile(
      "Bylaws.docx",
      lines.map((t) => faced(t, "Times New Roman", 23)).join(""),
    );
    await runAo(["open", file], {});
    editBody(file, inserted("seven Directors", "Of the two seats added, one is filled in 2027."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const p = paragraphOf(file, "seats added");
    expect(p).toContain('w:ascii="Times New Roman"');
    expect(p).toContain('<w:sz w:val="23"/>');
    expect(saved.text).toMatch(/new line "Of the two seats[^"]*" \([^)]*Times New Roman 11\.5 pt/u);
  });

  it("a new line takes no look from empty paragraphs", async () => {
    const empty = '<w:p><w:pPr><w:spacing w:line="480" w:lineRule="auto"/></w:pPr></w:p>';
    const text = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const file = wordFile(
      "Rule.docx",
      `${text("Summary.")}${empty}${empty}${empty}${text("Background.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("Background.", "A new paragraph of the rule."));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(paragraphOf(file, "new paragraph")).not.toContain('w:line="480"');
  });

  it("a new table takes the face of the text around it", async () => {
    const file = wordFile(
      "Form.docx",
      ["Section 3.", "List each school below.", "Section 4."]
        .map((t) => faced(t, "Arial", 24))
        .join(""),
    );
    await runAo(["open", file], {});
    editBody(file, inserted("List each school", "| School | Full time? |", "|  |  |"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const head = paragraphOf(file, "Full time?");
    expect(head).toContain('w:ascii="Arial"');
    expect(head).toContain('<w:sz w:val="24"/>');
  });

  it("a new row copies its neighbour row's run look whole, bold included", async () => {
    const bold = "<w:b/>";
    const file = wordFile(
      "Annual.docx",
      `${faced("Appropriations.", "Arial", 20)}${table([cell("Total", bold), cell("1,200", bold)], [cell("Grand total", bold), cell("3,400", bold)])}${faced("End.", "Arial", 20)}`,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("Total** | **1,200", "| Special appropriations | 2,200 |"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(paragraphOf(file, "2,200")).toContain("<w:b/>");
    expect(paragraphOf(file, "Special appropriations")).toContain("<w:b/>");
  });
});
