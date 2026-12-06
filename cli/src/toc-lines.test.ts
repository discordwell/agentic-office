// A table of contents outside a content control is one field over its entries' lines. A save that takes out some of
// those lines holds them and says that they are one field, not that its own check failed; one that takes out all of
// them takes the field whole.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (t: string): string => `<w:p>${run(t)}</w:p>`;
const field = (instr: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const BEGIN = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
const END = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const entry = (name: string, text: string, open: string, close: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${open}<w:hyperlink w:anchor="${name}" w:history="1">${run(text)}<w:r><w:tab/></w:r>${field(`PAGEREF ${name} \\h`, "2")}</w:hyperlink>${close}</w:p>`;
const heading = (name: string, id: number, text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/></w:p>`;
const GUIDE = `${para("Contents")}${entry("_Toc1", "Plants", BEGIN, "")}${entry("_Toc2", "Water", "", "")}${entry("_Toc3", "Soil", "", END)}${heading("_Toc1", 10, "Plants")}${para("Plants need light.")}${heading("_Toc2", 11, "Water")}${para("Water them in the morning.")}${heading("_Toc3", 12, "Soil")}${para("Use loose soil.")}`;

const isEntry = (l: string): boolean => l.includes("⟦field TOC");

describe("a table of contents outside a control", () => {
  it("is not cut: a save taking out some of its lines holds them, and says why and what to write", async () => {
    const file = wordFile("Guide.docx", GUIDE);
    await runAo(["open", file], {});
    const water = bodyLines(file).findIndex((l) => isEntry(l) && l.includes("Water")) + 1;
    editBody(file, (ls) => ls.filter((l) => !l.includes("Water")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      `body.md line ${water}: This line is one of the 3 lines of one ⟦field TOC⟧, which a save deletes whole or not at all: delete every line that holds it, or put this one back.`,
    );
    // The heading went, so the table's entry for it now points at nothing, and the receipt says so.
    expect(saved.text).toMatch(
      /Left pointing at nothing by this save:\n- body\.md line \d+: the table of contents lists 1 of its 3 headings/u,
    );
  });

  it("goes whole when every line of it is taken out", async () => {
    const file = wordFile("Guide.docx", GUIDE);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !isEntry(l)));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file)).not.toContain("TOC \\o");
  });
});
