// The print settings written after a file's name, read and written back.
import { expect, it } from "vitest";
import type { PrintSettings } from "@agentic-office/types";
import { printKind, printWords, readPrint } from "./words.ts";

const ok = (settings: PrintSettings): object => ({ ok: true, settings });

it("each print setting is read in any order for the kind of file it is for, and written back as it reads", () => {
  const handout = ok({ kind: "deck", pages: { as: "handout", perPage: 3, lines: true, paper: "Letter" }, hidden: false });
  expect(readPrint("deck", "")).toEqual(ok({ kind: "deck", pages: { as: "slides" }, hidden: false }));
  for (const words of [" 3 slides a page, lines for notes · Letter", "Letter · 3 slides per page · lines for notes", "3 slides a page, with lines for notes, Letter"]) expect(readPrint("deck", words)).toEqual(handout);
  expect(readPrint("deck", "slides with notes · hidden slides too")).toEqual(ok({ kind: "deck", pages: { as: "notes" }, hidden: true }));
  expect(readPrint("workbook", 'sheets "Ledger", "Totals" · as set')).toEqual(ok({ kind: "workbook", sheets: ["Ledger", "Totals"], asSet: true }));
  expect(readPrint("workbook", 'sheet "Ledger"')).toEqual(ok({ kind: "workbook", sheets: ["Ledger"], asSet: false }));
  expect(readPrint("word", "with changes")).toEqual(ok({ kind: "word", withChanges: true }));
  for (const words of [" · 6 slides a page, lines for notes · A4", " · slides with notes", "", " · hidden slides too"]) {
    const read = readPrint("deck", words);
    expect(read.ok && printWords(read.settings)).toBe(words);
  }
  expect(["a.PPTX", "b.xlsx", "c.docx", "d.pdf"].map(printKind)).toEqual(["deck", "workbook", "word", null]);
});

it("a print setting that the kind of file does not take is refused with those it does", () => {
  const why = (kind: "deck" | "word", words: string): string => {
    const read = readPrint(kind, words);
    return read.ok ? "" : read.why;
  };
  expect(why("deck", "5 slides a page")).toContain("1, 2, 3, 4, 6 or 9 slides a page");
  expect(why("deck", "slides · A4")).toContain("A4 is for a handout");
  expect(why("deck", "in colour")).toContain('"in colour" is not a print setting');
  expect(why("deck", "slides · slides with notes")).not.toBe("");
  expect(why("word", "3 slides a page")).toContain("for a Word file: write `with changes`");
});
