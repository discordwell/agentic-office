// A save of a PDF whose folder asks for several things, one of which cannot be written, gives one answer: what was
// written into the file, and the line that was not, with the form to write. It never says that nothing was saved of a
// file it wrote, nor that a page whose words it changed is as it was.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";
import { printedText } from "./testing/printed-words.ts";

afterEach(removeFolders);

const box = "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Renter) /TU (Renter) /DA (/Helv 11 Tf 0 g) /Rect [72 600 300 620] /P 3 0 R /F 4 >>";
/** Three pages of a line each; a field on the first. */
const sheets = textPdf(
  ["one", "two", "three"].map((n, k) => ({ lines: [`Tandem sheet ${n}`], ...(k === 0 ? { keys: " /Annots [10 0 R]" } : {}) })),
  " /AcroForm << /Fields [10 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 9 0 R >> >> >>",
  [box],
);

type Edit = readonly [path: string, change: (lines: string[]) => string[]];
const word: Edit = ["pages/02.md", (ls) => ls.map((l) => l.replace("sheet two", "sheet ten"))];
const field: Edit = ["fields.md", (ls) => ls.map((l) => (l.includes("Renter") ? `${l.trimEnd()} O. Wherry` : l))];
const note: Edit = ["notes.md", (ls) => [...ls, 'on page 3 "sheet three": the third']];
const page: Edit = ["page-order.md", (ls) => [...ls, "new page"]];
const badNote: Edit = ["notes.md", (ls) => [...ls, "p2: The last page needs a date."]];
const badField: Edit = ["fields.md", (ls) => [...ls, "{zz9zz9} Hired until: 4 May"]];
const badPage: Edit = ["page-order.md", (ls) => [...ls, ls.find((l) => l.startsWith("{")) ?? ""]];
const badWord: Edit = ["pages/01.md", (ls) => ls.map((l) => l.replace("sheet one", "sheet <b>one</b>"))];

async function saved(...edits: readonly Edit[]): Promise<{ file: string; exit: number; lines: string[]; wrote: boolean }> {
  const file = besides({ "Yard hire.pdf": sheets })["Yard hire.pdf"] ?? "";
  await runAo(["open", file], {});
  for (const [path, change] of edits) writeFileSync(join(`${file}.ao`, path), `${change(folderLines(file, path)).join("\n")}\n`);
  const before = readFileSync(file);
  const { exit, text } = await runAo(["save", file], {});
  return { file, exit, lines: text.split("\n"), wrote: !before.equals(readFileSync(file)) };
}
/** The lines that say nothing was saved, or that the file or its pages are as they were. */
const denials = (lines: readonly string[]): string[] => lines.filter((l) => /^Not saved|^Nothing was written|the file is as it was|pages (?:of .* )?are as they were/u.test(l));

describe("a save that writes a part and not another", () => {
  it.each([
    ["a word, not a note", [word, badNote], /^ {2}notes\.md line \d+ .*a new note is a line `on \{anchor\}: text`/u],
    ["a word, not a field", [word, badField], /^ {2}fields\.md line \d+ .*zz9zz9/u],
    ["a word, not the page list", [word, badPage], /^ {2}page-order\.md line \d+ page 1: line \d+ lists page 1 too/u],
    ["a page, not a note", [page, badNote], /^ {2}notes\.md line \d+ .*a new note is a line `on \{anchor\}: text`/u],
    ["a page, not a field", [page, badField], /^ {2}fields\.md line \d+ .*zz9zz9/u],
    ["a page, not a word", [page, badWord], /^ {2}pages\/01\.md line \d+: a page's words take no marks/u],
    ["a note, not the page list", [note, badPage], /^ {2}page-order\.md line \d+ page 1: line \d+ lists page 1 too/u],
    ["a field, not the page list", [field, badPage], /^ {2}page-order\.md line \d+ page 1: line \d+ lists page 1 too/u],
  ])("says so: %s", async (_, edits, bad) => {
    const r = await saved(...edits);
    expect({ wrote: r.wrote, exit: r.exit, denied: denials(r.lines) }).toEqual({ wrote: true, exit: 1, denied: [] });
    expect(r.lines.some((l) => l.startsWith("Saved "))).toBe(true);
    const at = r.lines.findIndex((l) => bad.test(l));
    expect(r.lines.slice(0, at).findLast((l) => !l.startsWith("  "))).toMatch(/^Not written/u);
  });

  it("claims nothing unchanged of a page whose words it changed, nor of bytes it wrote anew", async () => {
    const { file, exit, lines } = await saved(word, note);
    expect(exit).toBe(0);
    expect(await printedText(file, 2)).toContain("sheet ten");
    expect(lines.find((l) => l.startsWith("Proven unchanged: "))).toMatch(/^Proven unchanged: the content of page 1,/u);
    expect(lines.filter((l) => l.startsWith("Saved Yard hire.pdf: 1 note"))).toEqual(["Saved Yard hire.pdf: 1 note, in one revision added to the file with its new words."]);
  });

  it.each([
    ["a note", badNote],
    ["the page list", badPage],
  ])("says that nothing was saved where %s is all it was asked", async (_, bad) => {
    const r = await saved(bad);
    expect({ wrote: r.wrote, exit: r.exit, denied: denials(r.lines).length }).toEqual({ wrote: false, exit: 1, denied: 1 });
  });
});
