// What a table of contents collects and keeps, as Word's Update Table does: a heading inside a block content control
// or a table cell, at its level; no "TOC Heading" title and no paragraph whose own outline level is body text; a
// paragraph's own outline level only under \u; Word's line for a table that collects nothing left as it is; the words
// and breaks beside the field kept, and a table with anything else beside it left as it is, as the guide says.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import {
  begin,
  control,
  drawing,
  fld,
  PAGE_BREAK,
  para,
  run,
  table,
  toc,
  withTocStyles,
  WORD_TOC,
  writtenEntries,
} from "./testing/toc.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
const CURRENT = "Each save that changes the file keeps the table of contents";
const STALE = "The table of contents is out of date";
const LEFT = "A save leaves the table of contents as it is";
const edited = (from: string, to: string) => (lines: string[]) =>
  lines.map((l) => l.replace(from, to));
/** The main part from the contents heading to the first heading after the table. */
const tocXml = (file: string, until: string): string => {
  const xml = mainXml(file);
  return xml.slice(xml.indexOf("Contents"), xml.indexOf(until));
};

/** A guide whose table lists a heading in a block content control and one in a table cell. */
const held = (): string =>
  withTocStyles(
    wordFile(
      "Guide.docx",
      [
        para("Contents"),
        toc([
          [1, "Summary", "2"],
          [1, "Introduction", "2"],
          [2, "Cell heading", "3"],
        ]),
        PAGE_BREAK,
        para("Summary", "Heading1"),
        para("Words of the summary."),
        control("intro", para("Introduction", "Heading1"), para("Words in the control.")),
        table(para("Cell heading", "Heading2")),
        para("Last words."),
      ].join(""),
    ),
  );

describe("a table of contents collects", () => {
  it("a heading inside a block content control and one in a table cell, so a save keeps their entries", async () => {
    const file = held();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(readme(file)).toContain(CURRENT);
    editBody(file, edited("Last words.", "The last words."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("table of contents");
    expect(writtenEntries(file)).toEqual(["1 Summary⇥2", "1 Introduction⇥2", "2 Cell heading⇥3"]);
  });

  it("and says a heading inside a control takes no page a layout checked", async () => {
    const file = held();
    await runAo(["open", file], {});
    editBody(file, edited("# Summary", "# Summary of the year"));
    const saved = await runAo(
      ["save", file],
      drawing([
        ["Contents", "Summary 2", "Introduction 2", "Cell heading 3"],
        ["Summary of the year", "Words of the summary.", "Introduction", "Words in the control."],
        ["Cell heading", "Last words."],
      ]),
    );
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(
      /The table of contents was updated to the headings, with their pages as LibreOffice lays them out, but the page numbers of 1 entry were not checked: 1 heading inside a content control/u,
    );
    expect(writtenEntries(file)).toEqual([
      "1 Summary of the year⇥2",
      "1 Introduction⇥2",
      "2 Cell heading⇥3",
    ]);
  });

  it("no TOC Heading title and no heading whose own outline level is body text", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents", "TOCHeading"),
          toc([
            [1, "Summary", "2"],
            [1, "Next steps", "2"],
          ]),
          PAGE_BREAK,
          para("Summary", "Heading1"),
          para("Words of the summary."),
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:outlineLvl w:val="9"/></w:pPr>${run("Kept out")}</w:p>`,
          para("Next steps", "Heading1"),
          para("Last words."),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    expect(readme(file)).toContain(CURRENT);
    // Neither shows as a heading in the folder: Word's navigation leaves both out.
    expect(bodyLines(file).filter((l) => /# (?:Contents|Kept out)/u.test(l))).toEqual([]);
    editBody(file, edited("Last words.", "The last words."));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("table of contents");
    expect(writtenEntries(file)).toEqual(["1 Summary⇥2", "1 Next steps⇥2"]);
  });

  it("no TOC Heading title whose style takes Heading 1's level, unless the table listed it before", async () => {
    const make = (listed: boolean): string => {
      const file = withTocStyles(
        wordFile(
          listed ? "Almanac listed.docx" : "Almanac.docx",
          [
            para("In this almanac", "TOCHeading"),
            toc(
              [
                ...(listed ? [[1, "In this almanac", "1"] as const] : []),
                [1, "Gull counts", "2"],
                [1, "Tide marks", "2"],
              ],
              ' TOC \\o "1-1" \\h \\z \\u ',
            ),
            PAGE_BREAK,
            para("Gull counts", "Heading1"),
            para("Words of the counts."),
            para("Tide marks", "Heading1"),
            para("Last words."),
          ].join(""),
        ),
      );
      // The style as some files have it: on Heading 1 with no outline level of its own.
      editStyles(file, (xml) => xml.replace('<w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>', "</w:style>"));
      return file;
    };
    for (const listed of [false, true]) {
      const file = make(listed);
      await runAo(["open", file], {});
      expect(readme(file)).toContain(CURRENT);
      editBody(file, edited("# Tide marks", "# Wick trimming"));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const title = listed ? ["1 In this almanac⇥1"] : [];
      expect(writtenEntries(file)).toEqual([...title, "1 Gull counts⇥2", "1 Wick trimming⇥2"]);
    }
  });

  it("a paragraph's own outline level only where \\u asks for it", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents"),
          toc([[1, "Summary", "1"]], ' TOC \\o "1-3" \\h \\z '),
          para("Summary", "Heading1"),
          `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>${run("Own level")}</w:p>`,
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    expect(readme(file)).toContain(CURRENT);
  });

  it("each entry at its heading's level: a heading moved up a level moves its entry", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents"),
          toc([
            [1, "Summary", "1"],
            [2, "What we ran", "1"],
          ]),
          para("Summary", "Heading1"),
          para("What we ran", "Heading2"),
          para("Words."),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    expect(readme(file)).toContain(CURRENT);
    editBody(file, edited("## What we ran", "# What we ran"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("The table of contents was updated to the headings");
    expect(writtenEntries(file)).toEqual(["1 Summary⇥1", "1 What we ran⇥1"]);
  });
});

describe("a table of contents of the part a bookmark marks, as each of two joined files has its own", () => {
  const own = (name: string): string => ` TOC \\o "1-3" \\h \\z \\u \\b ${name} `;
  const marked = (name: string, id: number, blocks: string): string =>
    `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${blocks}<w:bookmarkEnd w:id="${id}"/>`;
  const joined = (second = "_JoinedFile_2"): string =>
    withTocStyles(
      wordFile(
        "Handbook.docx",
        [
          marked("_JoinedFile_1", 1, toc([[1, "Boats", "1"], [1, "Oars", "1"]], own("_JoinedFile_1")) + para("Boats", "Heading1") + para("Two of them.") + para("Oars", "Heading1") + para("Eight of them.")),
          marked("_JoinedFile_2", 2, toc([[1, "Tents", "2"]], own(second)) + para("Tents", "Heading1") + para("Four of them.")),
        ].join(""),
      ),
    );
  const withSails = (lines: string[]): string[] =>
    lines.flatMap((l) => (l.endsWith(" # Oars") ? ["# Sails", "Three of them.", l] : [l]));

  it("takes a new heading of its part, and the other's does not", async () => {
    const file = joined();
    await runAo(["open", file], {});
    expect(readme(file)).toContain(CURRENT);
    editBody(file, withSails);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(writtenEntries(file)).toEqual(["1 Boats⇥1", "1 Sails⇥1", "1 Oars⇥1", "1 Tents⇥2"]);
  });

  it("is left as it is where the file has no such bookmark", async () => {
    const file = joined("_JoinedFile_9");
    await runAo(["open", file], {});
    editBody(file, (lines) => withSails(lines).map((l) => l.replace("# Tents", "# Two tents")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(writtenEntries(file)).toEqual(["1 Boats⇥1", "1 Sails⇥1", "1 Oars⇥1", "1 Tents⇥2"]);
  });
});

describe("a table of contents inside a content control", () => {
  it("is written when a save updates it, though the folder shows it as one line", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          control("contents", para("Contents"), toc([[1, "Summary", "1"]])),
          para("Summary", "Heading1"),
          para("Words."),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    editBody(file, edited("# Summary", "# Summary of the year"));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("The table of contents was updated to the headings");
    expect(writtenEntries(file)).toEqual(["1 Summary of the year⇥1"]);
  });
});

describe("a table of contents with no headings", () => {
  it("is current while it shows Word's one line for none, and a save leaves it", async () => {
    const file = wordFile(
      "Plan.docx",
      [
        para("Contents"),
        `<w:p>${begin(WORD_TOC)}${run("No table of contents entries found.")}${fld("end")}</w:p>`,
        para("The plan's words."),
      ].join(""),
    );
    await runAo(["open", file], {});
    expect(readme(file)).toContain(CURRENT);
    const before = tocXml(file, "The plan");
    editBody(file, edited("The plan's words.", "The plan's new words."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("table of contents");
    expect(tocXml(file, "The plan")).toBe(before);
  });
});

describe("a rebuilt table of contents", () => {
  it("keeps the page break after its end, in the end's paragraph", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents"),
          toc(
            [
              [1, "Summary", "2"],
              [1, "Next steps", "2"],
            ],
            WORD_TOC,
            '<w:r><w:br w:type="page"/></w:r>',
          ),
          para("Summary", "Heading1"),
          para("Next steps", "Heading1"),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    editBody(file, edited("# Next steps", "# Next steps for the year"));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("The table of contents was updated to the headings");
    const xml = mainXml(file);
    expect(xml.match(/<w:br w:type="page"\/>/gu)).toHaveLength(1);
    expect(xml).toMatch(/w:fldCharType="end"\/><\/w:r><w:r><w:br w:type="page"\/><\/w:r><\/w:p>/u);
    expect(writtenEntries(file)).toEqual(["1 Summary⇥2", "1 Next steps for the year⇥2"]);
  });

  it("is left as it is, and the guide says so, where a drawing stands beside its field", async () => {
    const file = withTocStyles(
      wordFile(
        "Report.docx",
        [
          para("Contents"),
          toc(
            [[1, "Summary", "2"]],
            WORD_TOC,
            '<w:r><w:pict><v:rect style="width:20pt;height:10pt"/></w:pict></w:r>',
          ),
          para("Summary", "Heading1"),
        ].join(""),
      ),
    );
    await runAo(["open", file], {});
    expect(readme(file)).toContain(LEFT);
    expect(readme(file)).not.toContain(STALE);
    editBody(file, edited("# Summary", "# Summary of the year"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("table of contents");
    expect(mainXml(file)).toContain("<v:rect");
  });
});
