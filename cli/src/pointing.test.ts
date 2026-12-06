// What a save leaves pointing at nothing: a save deletes a table of contents that lives in a content control, and
// section breaks, and names each field it leaves pointing at nothing, which Word draws as "Error! Bookmark not
// defined.", and each section or page break it leaves with nothing after it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (t: string): string => `<w:p>${run(t)}</w:p>`;
const field = (instr: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const TOC_BEGIN = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
/** One entry of Word's table of contents: a link to the heading's bookmark and a PAGEREF to it. */
const entry = (name: string, text: string, page: string, open: string, close: string): string =>
  `<w:p>${open}<w:hyperlink w:anchor="${name}" w:history="1">${run(text)}<w:r><w:tab/></w:r>${field(`PAGEREF ${name} \\h`, page)}</w:hyperlink>${close}</w:p>`;
const END = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const CONTENTS = `<w:sdt><w:sdtPr><w:id w:val="12"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${para("Contents")}${entry("_Toc1", "Plants", "2", TOC_BEGIN, "")}${entry("_Toc2", "Water", "3", "", END)}</w:sdtContent></w:sdt>`;
const heading = (name: string, id: number, text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/></w:p>`;
const MARGINS =
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const sectionEnd = (landscape: boolean): string =>
  `<w:p><w:pPr><w:sectPr>${landscape ? '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' : '<w:pgSz w:w="11906" w:h="16838"/>'}${MARGINS}</w:sectPr></w:pPr></w:p>`;
/** A portrait section's break line, and a landscape one's: a section's line shows its page setup in [ ]. */
const PORTRAIT_BREAK = "[A4 portrait · margins 72 pt] ⟦section break";
const LANDSCAPE = "[A4 landscape";
const cell = (t: string): string => `<w:tc>${para(t)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("Plant")}${cell("Water")}</w:tr><w:tr>${cell("Fern")}${cell("Weekly")}</w:tr></w:tbl>`;
const CAPTION = `<w:p>${run("Table ")}<w:bookmarkStart w:id="20" w:name="_Ref1"/>${field("SEQ Table \\* ARABIC", "1")}<w:bookmarkEnd w:id="20"/>${run(": Watering")}</w:p>`;
const SEE = `<w:p>${run("As Table ")}${field("REF _Ref1 \\h", "1")}${run(" shows, ferns need water weekly.")}</w:p>`;
/** A REF the file had pointing at nothing before any save: not a save's to name. */
const STALE = `<w:p>${run("See ")}${field("REF _Ref9 \\h", "Table 9")}${run(".")}</w:p>`;

/** A guide: its table of contents, a portrait section, a landscape one with a captioned table, then a last section. */
const GUIDE = `${CONTENTS}${sectionEnd(false)}${heading("_Toc1", 10, "Plants")}${para("Plants need light.")}${CAPTION}${TABLE}${SEE}${STALE}${sectionEnd(true)}${heading("_Toc2", 11, "Water")}${para("Water them in the morning.")}`;

/** The receipt's lines under its heading of lines left pointing at nothing. */
const pointing = (text: string): string[] => {
  const lines = text.split("\n");
  const at = lines.indexOf("Left pointing at nothing by this save:");
  if (at < 0) return [];
  const after = lines.slice(at + 1);
  const end = after.findIndex((l) => !l.startsWith("- "));
  return end < 0 ? after : after.slice(0, end);
};

/** The line number of the body line that holds `words`. */
const lineWith = (file: string, words: string): number =>
  bodyLines(file).findIndex((l) => l.includes(words)) + 1;

async function opened(track = false): Promise<string> {
  const file = wordFile("Guide.docx", GUIDE);
  await runAo(["open", file, ...(track ? ["--track"] : [])], {});
  return file;
}

describe("a save takes out a table of contents and section breaks", () => {
  it.each([["direct", false] as const, ["tracked", true] as const])(
    "every line written over with a handout's, %s",
    async (_, track) => {
      const file = await opened(track);
      editBody(file, () => ["# Handout", "Water ferns weekly.", ""]);
      const saved = await runAo(["save", file], {});
      expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
      const again = await reopenedLines(file);
      expect(
        again.filter((l) => /⟦(?:table of contents|section break|block content)/u.test(l)),
      ).toEqual([]);
      // Tracked, the control and the breaks stay in the file as pending deletions until they are accepted.
      const xml = mainXml(file);
      expect([xml.includes("<w:sdt>"), xml.match(/<w:sectPr>/gu)?.length]).toEqual(
        track ? [true, 3] : [false, 1],
      );
    },
  );
});

// A first section can hold every header and footer the later sections show: its break taken out, the save passes its
// own check and the sections after it keep them.
describe("a save takes out the break of the section that holds the header", () => {
  it.each([
    ["alone", [PORTRAIT_BREAK]] as const,
    ["with the break after it", [PORTRAIT_BREAK, LANDSCAPE]] as const,
  ])("%s, and the pages after keep the header", async (_, gone) => {
    const own = `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgSz w:w="11906" w:h="16838"/>${MARGINS}</w:sectPr></w:pPr></w:p>`;
    const file = wordFile(
      "Report.docx",
      `${para("Cover.")}${own}${para("Body.")}${sectionEnd(true)}${para("End.")}`,
      para("Report header"),
      undefined,
      {},
      false,
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !gone.some((g) => l.includes(g))));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const xml = mainXml(file);
    expect(xml.match(/<w:sectPr>/gu)).toHaveLength(3 - gone.length);
    // The first section left refers to the header: every section after it shows that one.
    expect(xml.split("<w:sectPr>")[1]).toContain('<w:headerReference w:type="default"');
  });
});

describe("a save names what it leaves pointing at nothing, with what to write", () => {
  it("a kept table of contents whose headings it took out", async () => {
    const file = await opened();
    editBody(file, (ls) => ls.filter((l) => !/# Plants|# Water/u.test(l)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const contents = lineWith(file, "⟦table of contents");
    expect(pointing(saved.text)).toEqual([
      expect.stringMatching(new RegExp(`^- body\\.md line ${contents}: .*delete its line`, "u")),
    ]);
    // Without the table, the first section holds nothing: its break goes too.
    editBody(file, (ls) =>
      ls.filter((l) => !l.includes("⟦table of contents") && !l.includes(PORTRAIT_BREAK)),
    );
    const cleared = await runAo(["save", file], {});
    expect({ exit: cleared.exit, left: pointing(cleared.text) }).toEqual({ exit: 0, left: [] });
    expect(mainXml(file)).not.toContain("<w:sdt>");
  });

  it("a REF whose caption it took out, and not one that pointed at nothing before", async () => {
    const file = await opened();
    editBody(file, (ls) => ls.filter((l) => !l.includes(": Watering")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const see = lineWith(file, "As Table");
    expect(pointing(saved.text)).toEqual([
      expect.stringMatching(new RegExp(`^- body\\.md line ${see}: its ⟦field REF⟧`, "u")),
    ]);
    editBody(file, (ls) =>
      ls.map((l) => (l.includes("As Table") ? l.replace(/⟦field REF[^⟧]*⟧/u, "1") : l)),
    );
    const cleared = await runAo(["save", file], {});
    expect({ exit: cleared.exit, left: pointing(cleared.text) }).toEqual({ exit: 0, left: [] });
    expect(mainXml(file)).not.toContain("REF _Ref1");
  });

  it("a section break whose section it left with nothing in it", async () => {
    const file = wordFile(
      "Report.docx",
      `${para("Intro.")}${sectionEnd(false)}${para("A wide table.")}${sectionEnd(true)}${para("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !l.includes("A wide table.")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const landscape = lineWith(file, LANDSCAPE);
    expect(pointing(saved.text)).toEqual([
      expect.stringMatching(new RegExp(`^- body\\.md line ${landscape}: .*delete its line`, "u")),
    ]);
    editBody(file, (ls) => ls.filter((l) => !l.includes(LANDSCAPE)));
    const cleared = await runAo(["save", file], {});
    expect({ exit: cleared.exit, left: pointing(cleared.text) }).toEqual({ exit: 0, left: [] });
    expect(mainXml(file)).not.toContain('w:orient="landscape"');
  });

  it("a page break with nothing after it", async () => {
    const broken = `<w:p>${run("One.")}<w:r><w:br w:type="page"/></w:r></w:p>`;
    const file = wordFile("Notes.docx", `${broken}${para("Two.")}${para("Three.")}`);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !/Two\.|Three\./u.test(l)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(pointing(saved.text)).toEqual([
      expect.stringMatching(/^- body\.md line 1: .*⟦page break⟧/u),
    ]);
  });
});
