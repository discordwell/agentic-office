// A table of contents' page numbers as each page reads, from a layout: a stand-in soffice draws given pages of text. A
// section's page numbering restarts and formats them, and a footer's roman page number is no line of the body; a
// page counts from where a layout drew each folder line; a table shown as one line (in a content control) does not
// move the pages after it; a save whose edits moved a heading writes its new page though no entry's words changed;
// and a layout that fails is said so, with ao undo taking the whole save back.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import {
  control,
  drawing,
  PAGE_BREAK,
  para,
  SETUP,
  toc,
  withTocStyles,
  writtenEntries,
} from "./testing/toc.ts";
import { wordFile, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const edited = (from: string, to: string) => (lines: string[]) =>
  lines.map((l) => l.replace(from, to));
const LAID = "with their pages as LibreOffice lays them out.";

describe("a table of contents' page numbers", () => {
  it("read as the pages do: roman in the front matter, then from 1 where a section restarts them", async () => {
    const body = [
      para("Contents"),
      toc([
        [1, "Preface", "9"],
        [1, "Summary", "9"],
        [1, "Next steps", "9"],
      ]),
      PAGE_BREAK,
      para("Preface", "Heading1"),
      para("Words of the preface."),
      `<w:p><w:pPr><w:sectPr><w:pgNumType w:fmt="lowerRoman"/>${SETUP}</w:sectPr></w:pPr></w:p>`,
      para("Summary", "Heading1"),
      para("Words of the summary."),
      PAGE_BREAK,
      para("Next steps", "Heading1"),
      para("Last words."),
      `<w:sectPr><w:pgNumType w:start="1"/>${SETUP}</w:sectPr>`,
    ].join("");
    const file = withTocStyles(wordFileWithParts("Report.docx", body, []));
    await runAo(["open", file], {});
    editBody(file, edited("# Next steps", "# Next steps for the year"));
    // Each page's footer prints its number, first in the text as LibreOffice's PDF gives it.
    const saved = await runAo(
      ["save", file],
      drawing([
        ["i", "Contents", "Preface 9", "Summary 9", "Next steps for the year 9"],
        ["ii", "Preface", "Words of the preface."],
        ["1", "Summary", "Words of the summary."],
        ["2", "Next steps for the year", "Last words."],
      ]),
    );
    expect(saved.text).toContain(LAID);
    expect(writtenEntries(file)).toEqual([
      "1 Preface⇥ii",
      "1 Summary⇥1",
      "1 Next steps for the year⇥2",
    ]);
  });

  it("are not moved by a table in a content control whose second page opens with a long heading's entry", async () => {
    const long = "What we ran this summer at camp";
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          control(
            "contents",
            para("Contents"),
            toc([
              [1, "Summary", "9"],
              [1, long, "9"],
              [1, "Next steps", "9"],
            ]),
          ),
          PAGE_BREAK,
          para("Summary", "Heading1"),
          para("Words of the summary."),
          PAGE_BREAK,
          para(long, "Heading1"),
          para("More words."),
          PAGE_BREAK,
          para("Next steps", "Heading1"),
          para("Last words."),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    editBody(file, edited("# Next steps", "# Next steps for the year"));
    const saved = await runAo(
      ["save", file],
      drawing([
        ["Contents", "Summary 9"],
        [`${long} 9`, "Next steps for the year 9"],
        ["Summary", "Words of the summary."],
        [long, "More words."],
        ["Next steps for the year", "Last words."],
      ]),
    );
    expect(saved.text).toContain(LAID);
    expect(writtenEntries(file)).toEqual([
      "1 Summary⇥3",
      `1 ${long}⇥4`,
      "1 Next steps for the year⇥5",
    ]);
  });

  it("follow a heading an edit moved to another page, though no entry's words changed", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents"),
          toc([
            [1, "Summary", "2"],
            [1, "Next steps", "2"],
          ]),
          PAGE_BREAK,
          para("Summary", "Heading1"),
          para("Words of the summary."),
          para("Next steps", "Heading1"),
          para("Last words."),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    editBody(file, edited("Words of the summary.", "Words of the summary, now long."));
    const saved = await runAo(
      ["save", file],
      drawing([
        ["Contents", "Summary 2", "Next steps 2"],
        ["Summary", "Words of the summary, now long."],
        ["Next steps", "Last words."],
      ]),
    );
    expect(saved.text).toContain(
      "The table of contents' page numbers were brought to the pages as LibreOffice lays them out.",
    );
    expect(writtenEntries(file)).toEqual(["1 Summary⇥2", "1 Next steps⇥3"]);
  });

  it("are said not checked where LibreOffice is found but lays nothing out, and ao undo takes the save back", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents"),
          toc([[1, "Summary", "1"]]),
          para("Summary", "Heading1"),
          para("Words."),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    const bytes = readFileSync(file);
    editBody(file, edited("# Summary", "# Summary of the year"));
    const env = { PATH: process.env["PATH"] ?? "", SOFFICE: "/usr/bin/true" };
    const saved = await runAo(["save", file], env);
    expect(saved.text).toContain(
      "The table of contents was updated to the headings; its page numbers were not checked, as LibreOffice did not lay the file out (load_failed).",
    );
    expect((await runAo(["undo", file], env)).exit).toBe(0);
    expect(readFileSync(file).equals(bytes)).toBe(true);
  });
});
