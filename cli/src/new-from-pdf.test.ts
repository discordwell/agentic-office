// ao new <file.docx> --from <file.pdf> on a two-page report LibreOffice drew from a Word file (testing/from-pdf, its
// lines in survey.txt): the Word file holds the report's words once, in order, a paragraph a paragraph, the one the
// page end cuts too; its headings at their levels; the PDF's page set-up and body font; and the receipt says what
// it holds and what it left out. A tagged and an untagged drawing of the same report give the same body.
import { existsSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { FROM_PDF, fixtureWords, fromPdfFixture } from "./testing/from-pdf.ts";
import { wordFactsOf, wordsOf } from "./testing/pdf-word.ts";
import { mainXml } from "./testing/word.ts";

const MS = 120_000;
const source = fromPdfFixture;

/** The body's lines without their anchors, the end line too. */
const lines = (docx: string): string[] =>
  bodyLines(docx)
    .filter((l) => l !== "")
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

afterAll(removeCopies);

describe("a Word file from an untagged report PDF", () => {
  let made: { exit: number; text: string };
  let docx: string;
  let pdf: string;
  let before: Buffer;
  beforeAll(async () => {
    ({ pdf, docx } = source("survey.pdf"));
    before = readFileSync(pdf);
    made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  }, MS);

  it("says what it made, its page set-up and body font, and what its header and footer hold", () => {
    expect(made.exit).toBe(0);
    const said = made.text.split("\n");
    expect(said.slice(0, 4)).toEqual([
      "survey.docx: made from survey.pdf (2 pages): a title, 7 headings, 12 paragraphs, no lists.",
      "Its page set-up is the PDF's: A4 portrait, margins 20 mm; body text Calibri 11 pt.",
      `The running heads and feet are the Word file's header and footer, once each: "Quillby Reservoir survey" and page numbers, fields Word counts ("Page 1 of 2").`,
      "Carlito, a font of the PDF, is set as Calibri, which has its widths.",
    ]);
    expect(made.text).toContain("survey.docx.ao/ holds the document as text");
  });

  it("holds the report's words once, in order, and no text box, frame or line break", () => {
    const facts = wordFactsOf(docx);
    expect(facts.paragraphs.flatMap((p) => wordsOf(p.text))).toEqual(fixtureWords("survey.txt"));
    expect([facts.textBoxes, facts.frames, facts.breaks]).toEqual([0, 0, 0]);
  });

  it("writes the headings at their levels and the paragraph the page end cuts as one", () => {
    const body = lines(docx);
    expect(body.filter((l) => /^(?:#|\[Title\])/u.test(l))).toEqual([
      "[Title] Quillby Reservoir survey",
      "# Summary",
      "## Water levels",
      "### Spring readings",
      "### Autumn readings",
      "## Banks and paths",
      "## Overflow channel",
      "# Next steps",
    ]);
    const cut = body.filter((l) => l.startsWith("A note on method."));
    expect(cut).toHaveLength(1);
    expect(cut[0]).toContain("one on the bank and one from the water’s edge");
    expect(cut[0]).toMatch(/before the next winter\.$/u);
    expect(body.at(-1)).toBe("[A4 portrait · margins 56.7 pt] ⟦end of the document⟧");
  });

  it("sets the styles in the PDF's look", () => {
    const styles = readFileSync(`${docx}.ao/styles.md`, "utf8");
    expect(styles).toMatch(/^no marker +Normal · Calibri 11 · 8 pt after · line 1\.08 /mu);
    expect(styles).toMatch(/^# +Heading 1 · Calibri 16 bold /mu);
    expect(styles).toMatch(/^\[Title\] +Calibri 28 /mu);
  });

  it("leaves the PDF as it was", () => {
    expect(readFileSync(pdf).equals(before)).toBe(true);
  });
});

describe("a tagged drawing of the same report", () => {
  it("gives the same body as the untagged one", async () => {
    const plain = source("survey.pdf");
    const tagged = source("survey-tagged.pdf");
    expect((await runAo(["new", plain.docx, "--from", plain.pdf], { PATH: "" })).exit).toBe(0);
    const out = await runAo(["new", tagged.docx, "--from", tagged.pdf], { PATH: "" });
    expect(out.exit).toBe(0);
    expect(out.text).toContain('page numbers, fields Word counts ("Page 1 of 2")');
    expect(lines(tagged.docx)).toEqual(lines(plain.docx));
  }, 2 * MS);
});

describe("ao new --from refuses", () => {
  it("what it cannot make, in words that say why, and makes nothing", async () => {
    const { pdf, docx } = source("survey.pdf");
    const asked = async (...args: string[]) => (await runAo(["new", ...args], { PATH: "" })).text;
    expect(await asked(docx.replace(/docx$/u, "txt"), "--from", pdf)).toBe(
      `ao: --from makes a Word file (.docx) from Word files, a PDF, .doc, .rtf or .odt, a workbook (.xlsx) from a PDF's tables, an .xls, .ods, .csv or .tsv, a deck (.pptx) from a .ppt or .odp, a list (.csv) from a workbook's sheet, or a PDF (.pdf) from PDFs, pictures, Word files, workbooks and decks: ${docx.replace(/docx$/u, "txt")} from ${pdf} is none of these`,
    );
    expect(await asked(docx, "--from", pdf, "--from", pdf)).toBe("ao: --from takes one PDF for a Word file");
    expect(await asked(docx, "--from", join(FROM_PDF, "survey.txt"))).toBe(
      `ao: --from makes a Word file from a PDF (.pdf), .doc, .rtf or .odt, and ${join(FROM_PDF, "survey.txt")} is none of these`,
    );
    expect(await asked(docx, "--from", pdf, "--like", pdf)).toBe(
      "ao: --from and --like do not go together: a Word file made from a PDF takes the PDF's look",
    );
    expect(await asked(docx, "--from", `${pdf}.gone.pdf`)).toBe(`ao: no file ${pdf}.gone.pdf`);
    expect(existsSync(docx)).toBe(false);
    expect(await asked(pdf, "--from", pdf)).toBe(`ao: ${pdf} is there already: ao open opens it`);
  });

  it("a Word file that is there already, as ao new does", async () => {
    const { pdf, docx } = source("survey.pdf");
    expect((await runAo(["new", docx], { PATH: "" })).exit).toBe(0);
    rmSync(`${docx}.ao`, { recursive: true });
    const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(out).toEqual({ exit: 2, text: `ao: ${docx} is there already: ao open opens it` });
  }, MS);
});

describe("ao mcp's new", () => {
  it("takes from as the command line takes --from", async () => {
    const { pdf, docx } = source("survey.pdf");
    const s = aoServer({ PATH: "" });
    try {
      const answer = await s.service.call("new", { path: docx, from: pdf });
      expect(answer.isError).toBe(false);
      expect(answer.text).toMatch(/^survey\.docx: made from survey\.pdf \(2 pages\)/u);
      expect(mainXml(docx)).toContain('<w:pStyle w:val="Heading3"/>');
    } finally {
      await s.close();
    }
  }, MS);
});
