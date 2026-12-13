// A table a save writes of a few rows keeps whole on its page where it fits one, as Word's keep with next on its rows
// holds it, and stays with a short paragraph after it that comes before the next heading or the end: a note a page
// break between them would strand. A longer table, or one taller than a page, is not kept whole: its last two rows keep
// together, and its last row still keeps with the note, so the note never starts a page alone.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const LONG_NOTE = Array.from(
  { length: 12 },
  () => "Swap a shift with a friend and tell the desk.",
).join(" ");

/** A rota file: a heading, a line to write the table after, a note, the next heading and its text. */
function rota(note: string): string {
  return wordFile(
    "Library rota.docx",
    [
      para("Desk rota", "Heading1"),
      para("The desk opens at nine."),
      para(note),
      para("Keys", "Heading1"),
      para("The keys hang in the back office."),
    ].join(""),
  );
}

/** The table's rows written as new row lines after the line holding `after`. */
const withRows = (after: string, rows: readonly string[]) => (lines: string[]) => {
  const at = lines.findIndex((l) => l.includes(after));
  return [...lines.slice(0, at + 1), ...rows, ...lines.slice(at + 1)];
};
const row = (k: number): string => `| Desk ${k} | ${9 + (k % 8)}:00 | Volunteer ${k} |`;
const rows = (n: number): string[] => [
  "| Desk | Opens | Who |",
  ...Array.from({ length: n }, (_, k) => row(k + 1)),
];

/** Whether each row of the saved table keeps with the next: every paragraph of the row does. */
function keeps(file: string): boolean[] {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => {
    const paras = [...m[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)];
    return paras.length > 0 && paras.every((p) => p[0].includes("<w:keepNext/>"));
  });
}

async function saved(note: string, n: number): Promise<string> {
  const file = rota(note);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, withRows("The desk opens at nine.", rows(n)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}

describe("a new table", () => {
  it("that fits on a page keeps whole and with the short note after it, which the next heading follows", async () => {
    const file = await saved("Swap a shift by Friday noon.", 4);
    expect(keeps(file)).toEqual([true, true, true, true, true]);
    expect((await reopenedLines(file)).find((l) => l.includes("⟦table"))).toContain(
      "cells keep with next",
    );
  });

  it("keeps whole but not with a paragraph after it of more than a note's words", async () => {
    const file = await saved(LONG_NOTE, 4);
    expect(keeps(file)).toEqual([true, true, true, true, false]);
    expect((await reopenedLines(file)).find((l) => l.includes("⟦table"))).toContain(
      "kept on one page",
    );
  });

  it("of more than five short rows that fit a page keeps its last two rows together, and with the note after it", async () => {
    // 26 rows of one line and a header fit an A4 page; kept whole, such a table can move on and leave a page part empty.
    const file = await saved("Swap a shift by Friday noon.", 26);
    const k = keeps(file);
    expect([k.slice(1, -2).some((x) => x), k.at(-2), k.at(-1)]).toEqual([false, true, true]);
  });

  it("taller than a page is not kept whole, but its last two rows keep together and with the short note after it", async () => {
    const file = await saved("Swap a shift by Friday noon.", 60);
    const k = keeps(file);
    expect([k.slice(1, -2).some((x) => x), k.at(-2), k.at(-1)]).toEqual([false, true, true]);
  });
});
