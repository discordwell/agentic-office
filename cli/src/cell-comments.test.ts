// A comment on words the same save writes into a table cell goes to the paragraph that holds those words, not to a cell
// paragraph by its place, which the same save may delete. A cell rewritten as one paragraph and a new cell paragraph
// both take the comment in that save.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const cell = (...ps: string[]): string => `<w:tc>${ps.join("")}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const TERMS = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid>${row(cell(para("Item")), cell(para("Terms")))}${row(cell(para("Support")), cell(para("[Note: delete this row if not needed.]"), para(""), para("[Describe the support you give]")))}${row(cell(para("Audits")), cell(para("We keep these reports:")))}</w:tbl>${para("Signed below.")}`;

/** The text of the paragraph a comment's range starts in. */
const commented = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)]
    .filter((m) => m[0].includes("<w:commentRangeStart"))
    .map((m) => [...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""));

describe("a comment on words the same save writes into a cell", () => {
  it.each([
    [
      "a cell rewritten as one paragraph",
      "Support",
      (cells: string[]) => [
        cells[0] ?? "",
        cells[1] ?? "",
        "We give support by email within 4 hours. |",
      ],
      "within 4 hours",
      "We give support by email within 4 hours.",
    ],
    [
      "a new paragraph of a cell",
      "Audits",
      (cells: string[]) => [
        cells[0] ?? "",
        cells[1] ?? "",
        `${(cells[2] ?? "").replace(/ \|$/u, "")} ¶ Yearly audit |`,
      ],
      "Yearly audit",
      "Yearly audit",
    ],
  ] as const)("%s goes in with that save", async (_, label, rewrite, quote, holder) => {
    const file = wordFile("Order.docx", TERMS);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes(`| ${label} |`)
          ? [rewrite(l.split(" | ")).join(" | "), `↳ comment on "${quote}": Check this.`]
          : [l],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(commented(file)).toEqual([holder]);
    const again = await reopenedLines(file);
    expect(again.filter((l) => l.includes(`on "${quote}": Check this.`))).toHaveLength(1);
  });
});
