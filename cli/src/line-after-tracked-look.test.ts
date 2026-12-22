// A line added with changes tracked at the end of a cell or of the document, under a paragraph whose look a save before
// changed with changes tracked too: the new last paragraph holds the old one's mark, so it records the look the
// paragraph had before either save, and Reject All gives that back, where the save was refused for the later look.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { decided, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (...ps: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${ps.join("")}</w:tc>`;
const table = (...cells: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${"<w:gridCol w:w=\"4000\"/>".repeat(cells.length)}</w:tblGrid><w:tr>${cells.map((c) => cell(c)).join("")}</w:tr></w:tbl>`;
const HIVE = `${p(r("Hive form."))}${table(p(r("Bees fell by a third.")), p(r("None yet.")))}${p(r("Signed at noon."))}`;

const hive = (): string => wordFile("Hive.docx", HIVE);
const save = async (file: string, was: string, now: string) => {
  editBody(file, (ls) => ls.map((l) => l.replace(was, now)));
  return runAo(["save", file, "--track"], {});
};
const paragraphs = (xml: string): number => xml.match(/<w:p[ >]/gu)?.length ?? 0;

/** What each of two tracked saves changes, and the look the first gives, as markup. */
const LOOKS = [
  ["a cell's line centred", "| None yet.", "| [centered] None yet.", '<w:jc w:val="center"/>'],
  ["every cell's line spaced", "] ⟦table", " · cells 6 pt after] ⟦table", 'w:after="120"'],
  ["the document's last line centred", "Signed at", "[centered] Signed at", '<w:jc w:val="center"/>'],
  ["the document's last line in Arial", "Signed at", "[Arial 9 pt] Signed at", 'w:ascii="Arial"'],
] as const;

describe.each(LOOKS)("%s, then a line added under it", (_, was, now, look) => {
  it.each([
    ["in its look", ""],
    ["in a look of its own", "[right-aligned] "],
  ])("%s, saves and is given back by Reject All", async (_said, own) => {
    const file = hive();
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    const first = await save(file, was, now);
    expect(first.exit, first.text).toBe(0);
    expect(mainXml(file)).toContain(look);
    const last = was.includes("Signed");
    if (last)
      editBody(file, (ls) =>
        ls.flatMap((l) => (l.includes("⟦end of") ? [`${own}By the keeper.`, l] : [l])),
      );
    const second = last
      ? await runAo(["save", file, "--track"], {})
      : await save(file, "None yet.", `None yet. ¶ ${own}By the keeper.`);
    expect(second.exit, second.text).toBe(0);
    expect(bodyLines(file).join("\n")).toContain("By the keeper.");
    const kept = decided(file, "accept");
    expect(kept).toContain(look);
    expect(kept.includes('<w:jc w:val="right"/>')).toBe(own !== "");
    const back = decided(file, "reject");
    expect(wordsOf(back)).toBe("Hive form.Bees fell by a third.None yet.Signed at noon.");
    expect(paragraphs(back)).toBe(paragraphs(HIVE));
    expect(back).not.toMatch(/<w:jc |w:ascii="Arial"|w:after="120"/u);
  });
});
