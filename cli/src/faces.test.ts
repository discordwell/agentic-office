// A hand-set look is read, set and cleared in the folder, not shown only as [other formatting]: a redline's red words,
// a form's highlighted blanks and a converted file's whole-line fonts.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TNR = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/>';
const run = (text: string, props = ""): string =>
  `<w:r><w:rPr>${TNR}${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const RULE = `<w:p>${run("If you begin ")}${run("actual", '<w:color w:val="FF0000"/>')}${run(" construction of a source, you need a permit.")}</w:p>`;
const PLAIN = "<w:p><w:r><w:t>The forms are available from the regional office.</w:t></w:r></w:p>";
const BLANK =
  '<w:p><w:r><w:t xml:space="preserve">Provider: </w:t></w:r><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>[enter name of Provider]</w:t></w:r></w:p>';

const lineWith = (file: string, words: string): string =>
  bodyLines(file).find((l) => l.includes(words)) ?? "";
const swap = (file: string, from: string | RegExp, to: string): void =>
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
/** The runs of the paragraph that holds `words`, as markup. */
const paragraphOf = (file: string, words: string): string =>
  mainXml(file)
    .split("</w:p>")
    .find((p) => p.includes(words)) ?? "";

describe("hand-set faces in the folder", () => {
  it("a line shows its own font and size in its [ ], and words of another colour in a span", async () => {
    const file = wordFile("Rule.docx", `${RULE}${PLAIN}`);
    await runAo(["open", file], {});
    const rule = lineWith(file, "construction");
    expect(rule).toContain("[Times New Roman 12 pt]");
    expect(rule).toContain("[actual]{colour FF0000}");
    expect(rule).not.toContain("other formatting");
    expect(lineWith(file, "regional office")).not.toMatch(/\[|\]\{/u);
  });

  it("a span taken off gives its words their line's look, and a span written sets its words' own", async () => {
    const file = wordFile("Rule.docx", `${RULE}${PLAIN}`);
    await runAo(["open", file], {});
    swap(file, "[actual]{colour FF0000}", "actual");
    swap(file, "a permit", "[a permit]{highlight yellow}");
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const p = paragraphOf(file, "construction");
    expect(p).not.toContain('w:val="FF0000"');
    expect(p).toContain('<w:highlight w:val="yellow"/>');
    const rule = lineWith(file, "construction");
    expect(rule).toContain("[a permit]{highlight yellow}");
    expect(rule).not.toContain("colour");
  });

  it("face words written in a line's [ ] set the whole line, and taken off give it its style's", async () => {
    const file = wordFile("Rule.docx", `${RULE}${PLAIN}`);
    await runAo(["open", file], {});
    swap(file, "} The forms", "} [Arial 10 pt] The forms");
    swap(file, "[Times New Roman 12 pt] ", "");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const plain = paragraphOf(file, "regional office");
    expect(plain).toContain('w:ascii="Arial"');
    expect(plain).toContain('<w:sz w:val="20"/>');
    expect(paragraphOf(file, "construction")).not.toContain("Times New Roman");
    expect(lineWith(file, "regional office")).toContain("[Arial 10 pt]");
  });

  it("new words written over a highlighted blank take the look their line shows them in", async () => {
    const file = wordFile("Order.docx", BLANK);
    await runAo(["open", file], {});
    expect(lineWith(file, "Provider")).toMatch(
      /^\{[0-9a-z]{6}\} Provider: \[.*\]\{highlight yellow\}$/u,
    );
    swap(file, /Provider: .*$/u, "Provider: Quillon Ltd");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const p = paragraphOf(file, "Quillon");
    expect(p).toContain("Quillon Ltd");
    expect(p).not.toContain("w:highlight");
  });

  it("a span whose braces name no look is refused with the words a save takes", async () => {
    const file = wordFile("Rule.docx", RULE);
    await runAo(["open", file], {});
    swap(file, "{colour FF0000}", "{red ink}");
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("is not a look a save can set");
    // The words a save takes, as forms: an example colour is one a model copies (help-values.test.ts).
    expect(saved.text).toContain("colour RRGGBB or colour auto");
  });

  it("a new line written [like {anchor}] copies that line's paragraph look", async () => {
    const tabbed =
      '<w:p><w:pPr><w:ind w:left="720"/><w:tabs><w:tab w:val="right" w:leader="underscore" w:pos="8000"/></w:tabs></w:pPr><w:r><w:t xml:space="preserve">Borrower name</w:t></w:r><w:r><w:tab/></w:r></w:p>';
    const file = wordFile("Loan.docx", `${tabbed}${PLAIN}`);
    await runAo(["open", file], {});
    const anchor = /^\{([0-9a-z]{6})\}/u.exec(lineWith(file, "Borrower name"))?.[1] ?? "";
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.includes("regional office") ? [l, `[like {${anchor}}] Co-borrower name⇥`] : [l],
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const p = paragraphOf(file, "Co-borrower");
    expect(p).toContain('<w:ind w:left="720"/>');
    expect(p).toContain('w:leader="underscore"');
  });

  it("a table line shows its cells' own face, and a change there says where fonts change", async () => {
    const arial = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="18"/></w:rPr>';
    const cell = (text: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r>${arial}<w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("Term")}${cell("Net 30")}</w:tr></w:tbl>`;
    const file = wordFile("Order.docx", `${PLAIN}${table}<w:p/>`);
    await runAo(["open", file], {});
    expect(lineWith(file, "⟦table")).toContain("Arial 9 pt");
    expect(lineWith(file, "Net 30")).not.toContain("]{");
    swap(file, "Arial 9 pt", "Arial 10 pt");
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("fonts change on the cells' words");
  });

  it("a moved line keeps its paragraph's own indent and its hand-set face", async () => {
    const heading = `<w:p><w:pPr><w:ind w:left="720"/></w:pPr>${run("Name and SSN")}</w:p>`;
    const file = wordFile("Loan.docx", `${heading}${PLAIN}${RULE}`);
    await runAo(["open", file], {});
    const moved = lineWith(file, "Name and SSN");
    editBody(file, (lines) =>
      lines.flatMap((l) => (l === moved ? [] : l.includes("regional office") ? [l, moved] : [l])),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml.indexOf("Name and SSN")).toBeGreaterThan(xml.indexOf("regional office"));
    const p = paragraphOf(file, "Name and SSN");
    expect(p).toContain('<w:ind w:left="720"/>');
    expect(p).toContain('w:ascii="Times New Roman"');
  });

  it("a changed line of styles.md that no save reads is refused with its reason, not passed as no change", async () => {
    const table =
      '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const file = wordFile("Loan.docx", `${PLAIN}${table}<w:p/>`);
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "styles.md");
    chmodSync(path, 0o644);
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^table /mu);
    writeFileSync(path, text.replace(/^(table .*?) · /mu, "$1 · Arial 12 · "));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("no change was needed");
    expect(saved.text).toContain("Only a style's line here takes a change");
  });
});
