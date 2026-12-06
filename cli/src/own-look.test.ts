// A paragraph's own look on its line: each look word, such as boxed, shaded or spaced, is written and shown on the
// line, or refused with where it goes, and a cell's [shaded …] never goes into the cell as text.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string): string => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("When")}${cell("What")}</w:tr></w:tbl>`;
const lineOf = (file: string, words: string): string =>
  bodyLines(file).find((l) => l.includes(words)) ?? "";

describe("a paragraph's own look on its line", () => {
  it("a new line's border, fill and spacing are written and show on its line", async () => {
    const file = wordFile("Memo.docx", `${para("The memo's first line.")}${para("Last line.")}`);
    await runAo(["open", file], {});
    editBody(
      file,
      inserted("first line", "[boxed in 1F3864 · shaded EAF0F9 · 6 pt before] **Ask the office.**"),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file)).toMatch(/<w:pBdr>[\s\S]*w:fill="EAF0F9"[\s\S]*Ask the office\./u);
    const line = lineOf(file, "Ask the office.");
    for (const word of ["boxed in 1F3864", "shaded EAF0F9", "6 pt before"])
      expect(line).toContain(word);
  });

  it("a paragraph's own alignment and spacing show; text edits keep them, and a word taken off goes", async () => {
    const own = '<w:spacing w:after="240"/><w:jc w:val="center"/>';
    const file = wordFile("Memo.docx", `${para("A centred note.", own)}${para("Last line.")}`);
    await runAo(["open", file], {});
    expect(lineOf(file, "A centred note.")).toMatch(/\[[^\]]*12 pt after[^\]]*\]/u);
    expect(lineOf(file, "A centred note.")).toContain("centered");
    editBody(file, (ls) => ls.map((l) => l.replace("A centred note.", "A centred memo note.")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).toContain('<w:jc w:val="center"/>');
    editBody(file, (ls) => ls.map((l) => l.replace(/ · centered|centered · /u, "")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).not.toContain('<w:jc w:val="center"/>');
    expect(lineOf(file, "A centred memo note.")).not.toContain("centered");
  });

  it("a refused line's line to write instead keeps its own look words", async () => {
    const own = '<w:spacing w:after="240"/><w:jc w:val="center"/>';
    const file = wordFile("Memo.docx", `${para("A centred note.", own)}${para("Last line.")}`);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("A centred note.")
          ? l.replace("[", "[other formatting · ").replace("note.", "note, changed.")
          : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    const instead = saved.text.split("\n").find((l) => l.includes("write instead:")) ?? "";
    expect(instead).toContain("centered");
    expect(instead).toContain("12 pt after");
  });

  it("look words in a cell's [ ] are refused with where they go, not written as text", async () => {
    const file = wordFile("Memo.docx", `${para("Dates")}${TABLE}<w:p/>`);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("| When |", "| [shaded EAF0F9] When |")));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("[cells shaded EAF0F9]");
    expect(mainXml(file)).not.toContain("[shaded EAF0F9]");
  });

  it("look words before a row's cells are refused with where they go", async () => {
    const file = wordFile("Memo.docx", `${para("Dates")}${TABLE}<w:p/>`);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("| When |") ? l.replace(/^(\{\w+\}) /u, "$1 [shaded EAF0F9] ") : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("[cells shaded EAF0F9]");
  });
});
