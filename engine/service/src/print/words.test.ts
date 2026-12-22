// The print settings written after a file's name, read and written back.
import { describe, expect, it } from "vitest";
import { printKind, printWords, readPrint } from "./words.ts";

describe("a deck's print settings", () => {
  it("reads one slide a page when none is written", () => {
    expect(readPrint("deck", "")).toEqual({
      ok: true,
      settings: { kind: "deck", pages: { as: "slides" }, hidden: false },
    });
  });

  it("reads a handout with lines for notes and its paper, in any order", () => {
    const want = {
      ok: true,
      settings: {
        kind: "deck",
        pages: { as: "handout", perPage: 3, lines: true, paper: "Letter" },
        hidden: false,
      },
    };
    expect(readPrint("deck", " 3 slides a page, lines for notes · Letter")).toEqual(want);
    expect(readPrint("deck", "Letter · 3 slides per page · lines for notes")).toEqual(want);
    expect(readPrint("deck", "3 slides a page, with lines for notes, Letter")).toEqual(want);
  });

  it("reads notes pages and hidden slides", () => {
    expect(readPrint("deck", "slides with notes · hidden slides too")).toEqual({
      ok: true,
      settings: { kind: "deck", pages: { as: "notes" }, hidden: true },
    });
  });

  it("refuses a count a handout does not take, a paper for slides, and an unknown word, naming the forms", () => {
    const five = readPrint("deck", "5 slides a page");
    expect(five.ok).toBe(false);
    expect(!five.ok && five.why).toContain("1, 2, 3, 4, 6 or 9 slides a page");
    const paper = readPrint("deck", "slides · A4");
    expect(!paper.ok && paper.why).toContain("A4 is for a handout");
    const other = readPrint("deck", "in colour");
    expect(!other.ok && other.why).toContain('"in colour" is not a print setting ao reads for a deck: write');
    expect(readPrint("deck", "slides · slides with notes").ok).toBe(false);
  });

  it("writes the settings back as they read", () => {
    for (const words of [" · 6 slides a page, lines for notes · A4", " · slides with notes", "", " · hidden slides too"]) {
      const read = readPrint("deck", words);
      expect(read.ok && printWords(read.settings)).toBe(words);
    }
  });
});

describe("a workbook's and a Word file's print settings", () => {
  it("reads the sheets asked, in the order written, and the file's own scale", () => {
    expect(readPrint("workbook", 'sheets "Ledger", "Totals" · as set')).toEqual({
      ok: true,
      settings: { kind: "workbook", sheets: ["Ledger", "Totals"], asSet: true },
    });
    expect(readPrint("workbook", 'sheet "Ledger"')).toEqual({
      ok: true,
      settings: { kind: "workbook", sheets: ["Ledger"], asSet: false },
    });
  });

  it("reads changes shown in a Word file, and refuses a deck's words there", () => {
    expect(readPrint("word", "with changes")).toEqual({
      ok: true,
      settings: { kind: "word", withChanges: true },
    });
    const wrong = readPrint("word", "3 slides a page");
    expect(!wrong.ok && wrong.why).toContain("for a Word file: write `with changes`");
  });

  it("knows a file's kind by its name", () => {
    expect([printKind("a.PPTX"), printKind("b.xlsx"), printKind("c.docx"), printKind("d.pdf")]).toEqual([
      "deck",
      "workbook",
      "word",
      null,
    ]);
  });
});
