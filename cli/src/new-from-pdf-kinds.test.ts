// ao new --from on PDFs of other kinds (testing/from-pdf): nested numbered and bulleted lists become list paragraphs
// at their levels, tagged or not; a letter's address keeps a paragraph a line, with no space between; a table is a
// table; two columns and a picture are carried as the receipt says; a page that is a picture of a page is named and
// none of its words made up; a PDF with no words makes no file; and a section the PDF starts on a new page starts on
// one.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";
import { fixtureWords, fromPdfFixture } from "./testing/from-pdf.ts";
import { wordFactsOf, wordsOf } from "./testing/pdf-word.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";
import { HELVETICA, pages } from "./testing/stamp-pages.ts";

const MS = 120_000;

afterAll(removeCopies);

/** ao new --from on a fixture: its answer, its body's lines without anchors, and its paragraphs' words. */
async function made(name: string) {
  const { pdf, docx } = fromPdfFixture(name);
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  const there = existsSync(docx);
  return {
    out,
    docx,
    there,
    body: there ? bodyLines(docx).filter((l) => l !== "").map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, "")) : [],
    words: there ? wordFactsOf(docx).paragraphs.flatMap((p) => wordsOf(p.text)) : [],
  };
}

describe("nested lists", () => {
  it.each(["bookings.pdf", "bookings-tagged.pdf"])(
    "%s: each item a list paragraph at its level, of its kind",
    async (name) => {
      const m = await made(name);
      expect(m.out.text.split("\n")[0]).toBe(
        `${name.replace(".pdf", ".docx")}: made from ${name} (1 page): a title, 2 headings, 3 paragraphs, 2 lists.`,
      );
      const levels = wordFactsOf(m.docx).paragraphs.flatMap((p) => (p.level === null ? [] : [p.level]));
      expect(levels).toEqual([0, 0, 1, 1, 0, 1, 1, 0, 0, 0, 1, 1, 0]);
      expect(m.body.filter((l) => l.includes("⟨"))).toEqual([
        "[List Number] - ⟨1.⟩ Choose the room and the hours you need.",
        "[List Number] - ⟨2.⟩ Check the diary for the dates that are still free.",
        "  - ⟨o⟩ The main hall seats eighty people.",
        "  - ⟨o⟩ The small room seats twelve and has its own kitchen.",
        "[List Number] - ⟨3.⟩ Send the form with the deposit.",
        "[List Number]   - ⟨a.⟩ The deposit is a quarter of the hire charge.",
        "[List Number]   - ⟨b.⟩ It is returned within a month if the rooms are left clean.",
        "[List Number] - ⟨4.⟩ Wait for the secretary’s letter before you tell your guests.",
        "- ⟨•⟩ tables and chairs for the main hall",
        "- ⟨•⟩ a tea urn and cups for forty",
        "  - ⟨o⟩ the urn must be emptied after use",
        "  - ⟨o⟩ cups go back on the trolley, not the shelf",
        "- ⟨•⟩ a first aid box, kept by the kitchen door",
      ]);
      expect(m.words).toEqual(fixtureWords("bookings.txt"));
    },
    MS,
  );
});

describe("a one-page letter", () => {
  it("keeps the address a paragraph a line with no space between, the spaces set apart, and every word", async () => {
    const m = await made("letter.pdf");
    expect(m.out.exit).toBe(0);
    expect(m.body.slice(0, 4)).toEqual([
      "[0 pt after] Wenna Prothick",
      "[0 pt after] 14 Fell Lane",
      "Brackenby BR3 9QT",
      "[12 pt before] 21 December 2026",
    ]);
    expect(m.body).toContain("[36 pt before] Wenna Prothick");
    expect(readFileSync(`${m.docx}.ao/styles.md`, "utf8")).toMatch(
      /^no marker +Normal · times new roman 12 · 6 pt after · line 1\.15 /imu,
    );
    expect(m.words).toEqual(fixtureWords("letter.txt"));
    expect(wordFactsOf(m.docx).breaks).toBe(0);
  }, MS);
});

describe("a report with a table", () => {
  it("writes the table as a table, a row line a row of the PDF's, and counts it", async () => {
    const m = await made("table.pdf");
    expect(m.out.text.split("\n")[0]).toBe(
      "table.docx: made from table.pdf (1 page): a title, 4 headings, 5 paragraphs, no lists, 1 table.",
    );
    expect(m.out.text).toContain('header and footer, once each: page numbers, fields Word counts ("1").');
    expect(m.body.map((l) => l.replace(/\[[^\]]*\] /gu, ""))).toContain("| Church gate | 120 | Ruts filled, new stone | 840 |");
    expect(m.words).toEqual(fixtureWords("table.txt"));
  }, MS);
});

describe("a page in two columns", () => {
  it("reads down each column, joins the paragraph the column end cuts, sets a section of two columns, and says so", async () => {
    const m = await made("columns.pdf");
    expect(m.out.text).toContain(
      "Its text is set in two columns on page 1, as in the PDF: a section of the Word file for each run of it, whose words flow from column to column.",
    );
    expect(m.body.filter((l) => l.startsWith("The proposal is that cars park"))[0]).toMatch(
      /a small card for the windscreen is being printed/u,
    );
    expect(m.words).toEqual(fixtureWords("columns.txt"));
  }, MS);
});

describe("a page with a picture", () => {
  it("says the picture is not carried and names the font Word has not", async () => {
    const m = await made("picture.pdf");
    expect(m.out.text).toContain("The pictures on page 1 are not in the Word file.");
    expect(m.out.text).toContain(
      "DejaVu Sans, a font of the PDF, is not one Word has: it is set as Arial, the nearest ao knows, so lines may end elsewhere.",
    );
    expect(m.body).toContain("## What to change next year");
  }, MS);
});

describe("pages with no words", () => {
  it("a scan alone: no file, exit 2, and why", async () => {
    const m = await made("scan.pdf");
    expect(m.out).toEqual({
      exit: 2,
      text: "ao: scan.pdf has no words: its one page is a picture of a page (a scan), and reading a scan's words needs OCR, which ao does not do. Nothing was made. To have its words, run a text recognition (OCR) tool over the PDF first, then ao new --from the PDF it gives.",
    });
    expect(m.there).toBe(false);
  });

  it("shapes only: no file, exit 2", async () => {
    const m = await made("no-words.pdf");
    expect(m.out.exit).toBe(2);
    expect(m.out.text).toBe(
      "ao: no-words.pdf has no words on any of its 2 pages, so a Word file made from it would hold none. Nothing was made.",
    );
    expect(m.there).toBe(false);
  });

  it("a scan among pages of words: the page named, none of its words made up", async () => {
    const m = await made("mixed.pdf");
    expect(m.out.exit).toBe(0);
    expect(m.out.text).toContain(
      "Page 2 is a picture of a page (a scan): none of its words are in the Word file, and the page is not in it as a picture either; reading them needs OCR, which ao does not do.",
    );
    expect(m.words).toEqual(fixtureWords("table.txt"));
  }, MS);

  it("two scans after a page of words: both named, in the plural", async () => {
    const m = await made("scans.pdf");
    expect(m.out.text).toContain(
      "Pages 2 and 3 are pictures of pages (scans): none of their words are in the Word file, and the pages are not in it as pictures either; reading them needs OCR, which ao does not do.",
    );
    expect(m.words).toEqual(fixtureWords("table.txt"));
  }, MS);
});

describe("a scan with a text layer under it", () => {
  it("carries the layer's words, says whose they are, and that the scan is not in the file", async () => {
    const m = await made("ocr.pdf");
    expect(m.out.text).toContain(
      "Page 1 is a scan with a text layer under it: the Word file has the layer's words as the PDF holds them, which ao did not read from the picture and cannot check; the scan itself is not in it.",
    );
    expect(m.out.text).not.toContain("The pictures on page 1");
    expect(m.words).toEqual(
      wordsOf(
        "Thank you for your letter of 9 December about the hedge that runs between my garden and the north lawn. I agree that it has grown too tall to cut from a step ladder.",
      ),
    );
  }, MS);
});

describe("a PDF whose few words sit at the foot of its page, in a font it gives no name", () => {
  it("is made with room for its text and the style's own font, where the save refused the page", async () => {
    const crypt = join(import.meta.dirname, "../../engine/service/src/core/pdf/objects/crypt/testing/aes.pdf");
    const pdf = written("Lone line.pdf", new Uint8Array(readFileSync(crypt)));
    const docx = pdf.replace(/\.pdf$/u, ".docx");
    const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(out.exit).toBe(0);
    expect(out.text.split("\n").slice(0, 2)).toEqual([
      "Lone line.docx: made from Lone line.pdf (1 page): no headings, 2 paragraphs, no lists.",
      "Its page set-up is the PDF's: Letter portrait, margins 74 pt top, 0 pt right, 0 pt bottom, 0 pt left; body text 12 pt.",
    ]);
    // The page's one form field holds a name, above the line.
    expect(bodyLines(docx)[0]).toMatch(/^\{[0-9a-z]{6}\} Ada Lovelace$/u);
    expect(bodyLines(docx)[1]).toMatch(/^\{[0-9a-z]{6}\} Hello, encrypted world$/u);
    expect(readFileSync(`${docx}.ao/styles.md`, "utf8")).toMatch(/^no marker +Normal · Calibri 12 · /mu);
  }, MS);
});

describe("a section a page, under a running head that holds a number", () => {
  it("names the running head once, apart from the page numbers", async () => {
    const m = await made("breaks.pdf");
    expect(m.out.text).toContain(
      'header and footer, once each: "Quernby lane orchard, notes for year 3" and page numbers, fields Word counts ("1").',
    );
  }, MS);

  it("reads the bottom margin as the top where every page ends early", async () => {
    const m = await made("breaks.pdf");
    expect(m.out.text.split("\n")[1]).toBe(
      "Its page set-up is the PDF's: A5 portrait, margins 17 mm top, 15 mm right, 17 mm bottom, 15 mm left; body text Calibri 11 pt.",
    );
  }, MS);

  it("starts each section on a new page where the page before ends early, and keeps every word", async () => {
    const m = await made("breaks.pdf");
    expect(m.body.filter((l) => l.includes("# "))).toEqual([
      "# Winter pruning",
      "[page break before] # Spring blossom",
      "[page break before] # Autumn picking",
    ]);
    expect(m.words).toEqual(fixtureWords("breaks.txt"));
  }, MS);
});

/** A Letter page of Helvetica lines: one a black box partly covers, one in white and one invisible. */
const unseenPdf = (): Uint8Array =>
  letterPage([
    "BT /F1 12 Tf 72 700 Td (The spare key for the hut is kept with the neighbour at number 41 on the corner.) Tj ET",
    "BT /F1 12 Tf 72 680 Td (The gate is to be locked behind you when you leave the garden.) Tj ET",
    "1 1 1 rg BT /F1 12 Tf 72 660 Td (the draft only, not for the tenants.) Tj ET 0 g",
    "BT 3 Tr /F1 12 Tf 72 640 Td (checked by the office.) Tj ET",
    "0 g 395 696 70 16 re f",
  ]);

describe("text the PDF does not show", () => {
  it("leaves out the words a box drawn over them hides, as the page shows them", async () => {
    const pdf = written("hut-note.pdf", unseenPdf());
    const docx = pdf.replace(/\.pdf$/u, ".docx");
    expect((await runAo(["new", docx, "--from", pdf], { PATH: "" })).exit).toBe(0);
    expect(bodyLines(docx)[0]?.replace(/^\{[0-9a-z]{6}\} /u, "")).toBe(
      "The spare key for the hut is kept with the neighbour at numbe orner. The gate is to be locked behind you when you leave the garden.",
    );
  }, MS);

  it("says by kind and page what it left out: under a box, white, invisible", async () => {
    const pdf = written("hut-note.pdf", unseenPdf());
    const out = await runAo(["new", pdf.replace(/\.pdf$/u, ".docx"), "--from", pdf], { PATH: "" });
    expect(out.text).toContain(
      "Left out, as the PDF does not show it: text under a box drawn over it on page 1 (13 characters), white text on page 1 (36 characters) and invisible text on page 1 (22 characters).",
    );
  }, MS);
});

/** A Letter page of one line, with a file attached to the PDF. */
const attachedPdf = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(tally.csv) 6 0 R] >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", "BT /F1 12 Tf 72 700 Td (The hut is kept locked from the first frost until the spring.) Tj ET"),
    HELVETICA,
    "<< /Type /Filespec /F (tally.csv) /UF (tally.csv) /EF << /F 7 0 R >> >>",
    stream("/Type /EmbeddedFile", "pots,12\n"),
  ]);

describe("a PDF's notes and attachments", () => {
  it("are named as not in the Word file", async () => {
    const pdf = written("hut.pdf", attachedPdf());
    expect((await runAo(["open", pdf], { PATH: "" })).exit).toBe(0);
    addNotes(pdf, ['on page 1 "kept locked": the key is with the warden.']);
    expect((await runAo(["save", pdf], { PATH: "" })).exit).toBe(0);
    await runAo(["close", pdf], { PATH: "" });
    const out = await runAo(["new", pdf.replace(/\.pdf$/u, ".docx"), "--from", pdf], { PATH: "" });
    expect(out.text).toContain('Not in the Word file: the PDF\'s note (page 1) and its attachment "tally.csv".');
  }, MS);
});

describe("a blank page between pages of words", () => {
  it("is named, as the Word file has no page for it", async () => {
    const line = (words: string): string => `BT /F1 12 Tf 72 700 Td (${words}) Tj ET`;
    const pdf = written(
      "hut-rota.pdf",
      pages([line("The hut is swept on the first day of the month."), "", line("The hut is aired on the last day.")]),
    );
    const out = await runAo(["new", pdf.replace(/\.pdf$/u, ".docx"), "--from", pdf], { PATH: "" });
    expect(out.text).toContain("Page 2 is blank: the Word file has no page for it.");
  }, MS);
});

/** Three pages of one line each, the second Letter landscape between two Letter portrait. */
const turnedPdf = (): Uint8Array => {
  const line = (words: string, y = 708.5): string => stream("", `BT /F1 12 Tf 72 ${y} Td (${words}) Tj ET`);
  const page = (w: number, h: number, n: number): string =>
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Contents ${n} 0 R /Resources << /Font << /F1 9 0 R >> >> >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 >>",
    page(612, 792, 6),
    page(792, 612, 7),
    page(612, 792, 8),
    line("The hut rota runs from the first week of the year."),
    line("The wide page holds the rota for the summer weeks.", 528.5),
    line("The rota is kept on the board by the door."),
    HELVETICA,
  ]);
};

describe("a page turned among upright ones", () => {
  it("is a section of its own, its page set-up the PDF's", async () => {
    const pdf = written("hut-year.pdf", turnedPdf());
    const docx = pdf.replace(/\.pdf$/u, ".docx");
    const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(out.text.split("\n")[1]).toBe(
      "Its page set-up is the PDF's: Letter portrait, margins 72 pt; page 2 Letter landscape, margins 72 pt, a section of its own; body text Arial 12 pt.",
    );
    expect(bodyLines(docx).flatMap((l) => (l === "" ? [] : [l.replace(/^\{[0-9a-z]{6}\} /u, "")]))).toEqual([
      "The hut rota runs from the first week of the year.",
      "[Letter portrait · margins 72 pt] ⟦section break · next page⟧",
      "The wide page holds the rota for the summer weeks.",
      "[Letter landscape · margins 72 pt] ⟦section break · next page⟧",
      "The rota is kept on the board by the door.",
      "[Letter portrait · margins 72 pt] ⟦end of the document⟧",
    ]);
  }, MS);
});

