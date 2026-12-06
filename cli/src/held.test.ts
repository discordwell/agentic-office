// What a save holds back, and what it places: a comment that quotes words added to a row in the same save, a table
// written after a section break's line, and a cell's last paragraph taken out, reported as that paragraph.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (...paras: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paras.map((p) => `<w:p><w:r><w:t xml:space="preserve">${p}</w:t></w:r></w:p>`).join("")}</w:tc>`;
const table = (...rows: string[][]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;
const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

describe("what a save holds back", () => {
  it("a comment under a row quotes words the same save adds to one of its cells", async () => {
    const file = wordFile(
      "Order.docx",
      `${para("Key terms.")}${table([cell("Payment terms"), cell("[fill in payment terms]")])}${para("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.includes("[fill in payment terms]") || l.includes("\\[fill in payment terms\\]")
          ? [
              l.replace(/\\?\[fill in payment terms\\?\]/u, "Net 30 from the invoice date"),
              '  ↳ comment on "Net 30 from the invoice date": Confirm with finance.',
            ]
          : [l],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("No cell of this row holds");
    expect(saved.exit).toBe(0);
    expect(mainXml(file)).toContain("w:commentRangeStart");
    expect(bodyLines(file).join("\n")).toContain("Confirm with finance.");
  });

  it("a table written after a section break's line goes in after it", async () => {
    const section =
      '<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr><w:r><w:t>Section one ends.</w:t></w:r></w:p>';
    const file = wordFile("Loan.docx", `${section}${para("Section two.")}`);
    await runAo(["open", file], {});
    const lines = bodyLines(file);
    expect(lines.some((l) => l.includes("⟦section break"))).toBe(true);
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("⟦section break") ? [l, "| School | Years |", "|  |  |"] : [l],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/section_mark|`rows`|`cells`/u);
    expect(saved.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml.indexOf("School")).toBeGreaterThan(xml.indexOf("Section one ends."));
    expect(xml.indexOf("School")).toBeLessThan(xml.indexOf("Section two."));
  });

  it("lines taken out that a held line keeps in the document are named, not laid out again unsaid", async () => {
    const file = wordFile(
      "Handout.docx",
      ["Alpha stays.", "Beta goes.", "Gamma goes.", "Delta stays."].map(para).join(""),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.includes("Alpha")
          ? [l, "See [the form](https://example.org/form) for details."]
          : l.includes("Beta") || l.includes("Gamma")
            ? []
            : [l.replace("Delta stays.", "Delta stays here.")],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("stays here");
    expect(saved.text).toContain("cannot carry a link");
    expect(saved.text).toMatch(/not deleted.*2 lines of body\.md you took out/u);
  });

  it("a new line of only a break is refused with the way to start a page, and no empty line to write", async () => {
    const file = wordFile("Loan.docx", ["Section three.", "Section four."].map(para).join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) => (l.includes("three") ? [l, "[Normal] ⟦page break⟧"] : [l])),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("[page break before]");
    expect(saved.text).not.toMatch(/write instead: \[[^\]]*\]\s*$/mu);
  });

  it("[page break before] on a line starts its paragraph on a new page", async () => {
    const file = wordFile("Loan.docx", ["Section three.", "Section four."].map(para).join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.replace(/^(\{[0-9a-z]{6}\}) Section four/u, "$1 [page break before] Section four"),
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const xml = mainXml(file);
    const four = xml.split("</w:p>").find((p) => p.includes("Section four")) ?? "";
    expect(four).toContain("<w:pageBreakBefore/>");
  });

  it("a cell's last paragraph taken out is reported as that paragraph, not as words cut across its mark", async () => {
    const file = wordFile(
      "Order.docx",
      `${para("Terms.")}${table([cell("Start"), cell("Option A", "Fill in custom start date")])}${para("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace(/ ¶ (?:\{[0-9a-z]{6}\} )?Fill in custom start date/u, "")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain('deleted "Fill in custom start date"');
    expect(saved.text).not.toContain("Option A ¶");
  });

  it("lines taken out around a section break are deleted, and the section break's line is named", async () => {
    const ends =
      '<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>Part one ends.</w:t></w:r></w:p>';
    const file = wordFile(
      "Handout.docx",
      `${para("Alpha.")}${para("Beta.")}${ends}${para("Gamma.")}${para("Delta.")}${para("End.")}`,
    );
    await runAo(["open", file], {});
    const gone = ["Beta.", "⟦section break", "Gamma.", "Delta."];
    editBody(file, (lines) => lines.filter((l) => !gone.some((g) => l.includes(g))));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toMatch(
      /\n {2}write instead: \{[0-9a-z]{6}\} \[[^\]]*\] ⟦section break · next page⟧/u,
    );
    expect(saved.text).not.toMatch(/section_mark|holds no text/u);
    const xml = mainXml(file);
    expect(["Beta.", "Gamma.", "Delta."].filter((t) => xml.includes(t))).toEqual([]);
    expect(xml.match(/<w:sectPr>/gu)?.length).toBe(2);
  });

  it("a line taken out with its footnote reference takes the note with it, and the save stands", async () => {
    const ref = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    const noted = (text: string, id: number): string =>
      `<w:p><w:r><w:t>${text}</w:t></w:r>${ref(id)}</w:p>`;
    const file = wordFileWithNotes(
      "Statement.docx",
      `${para("Alpha.")}${noted("Beta.", 1)}${noted("Gamma.", 2)}${para("End.")}`,
      ["First note.", "Second note."],
    );
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.filter((l) => !l.includes("Beta.")));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const notes = mainXml(file, "/word/footnotes.xml");
    expect(notes).not.toContain("First note.");
    expect(notes).toContain("Second note.");
  });

  it("lines taken out so that most lines have another style leave the lines kept reading as written", async () => {
    const styled = (style: string, text: string): string =>
      `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const quotes = ["One.", "Two.", "Three.", "Four."].map((t) => styled("Quote", t));
    const plain = ["Five.", "Six.", "Seven."].map(para);
    const file = wordFile("Memo.docx", [...quotes, ...plain].join(""));
    await runAo(["open", file], {});
    const gone = ["One.", "Two.", "Three."];
    editBody(file, (lines) => lines.filter((l) => !gone.some((g) => l.endsWith(` ${g}`))));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(bodyLines(file).find((l) => l.endsWith(" Four."))).toMatch(/\[Quote\] Four\.$/u);
  });
});
