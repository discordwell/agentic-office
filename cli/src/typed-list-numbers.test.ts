// A list numbered "a)" or "(i)" in the folder. Its items show their numbers, ⟨a)⟩; a new item in the list takes the
// next; and new item lines typed "- a) …" where no list is start a list numbered that way, as Word's automatic
// numbered lists number one typed "a) " at a paragraph's start: in a document whose items have List Paragraph, and in
// one whose items have no paragraph style of their own.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, ppr = ""): string =>
  `<w:p>${ppr === "" ? "" : `<w:pPr>${ppr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const item = (text: string, numId: number, style: string | null): string =>
  para(
    text,
    `${style === null ? "" : `<w:pStyle w:val="${style}"/>`}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`,
  );
/** One level of a list definition, as Word writes it. */
const definition = (id: number, fmt: string, text: string): string =>
  `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>`;
const LIST_PARAGRAPH =
  '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>';

function editPart(file: string, part: string, edit: (xml: string) => string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, part as PartName);
  const text = edit(read?.ok === true ? read.xml.text : "");
  const r = replaceParts(opened.doc, [{ part: part as PartName, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

/**
 * Recommendations numbered a) to c) and steps numbered 1. and 2., under the numbering definitions given, each item
 * with `style` or none.
 */
function lists(style: string | null): string {
  const file = wordFile(
    "Report.docx",
    [
      para("Recommendations:"),
      item("Open bookings early.", 20, style),
      item("Price by demand.", 20, style),
      item("Survey every event.", 20, style),
      para("Steps:"),
      item("Book the hall.", 21, style),
      item("Pay the deposit.", 21, style),
      para("Reasons:"),
      para("The end."),
    ].join(""),
  );
  editPart(file, "/word/numbering.xml", (xml) =>
    xml
      .replace(
        /(<w:numbering[^>]*>)/u,
        `$1${definition(20, "lowerLetter", "%1)")}${definition(21, "decimal", "%1.")}`,
      )
      .replace(
        "</w:numbering>",
        '<w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num><w:num w:numId="21"><w:abstractNumId w:val="21"/></w:num></w:numbering>',
      ),
  );
  if (style !== null)
    editPart(file, "/word/styles.xml", (xml) =>
      xml.replace("</w:styles>", `${LIST_PARAGRAPH}</w:styles>`),
    );
  return file;
}

/** The computed numbers of the lines holding these words, in the folder laid out anew. */
const numbersOf = (lines: readonly string[], ...words: string[]): (string | null)[] =>
  words.map((w) => /⟨([^⟩]*)⟩/u.exec(lines.find((l) => l.includes(w)) ?? "")?.[1] ?? null);

describe("a list numbered a)", () => {
  it("shows its numbers, and a new item at its end takes the next", async () => {
    const file = lists("ListParagraph");
    await runAo(["open", file], {});
    expect(numbersOf(bodyLines(file), "Open bookings", "Survey every")).toEqual(["a)", "c)"]);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes("Survey every") ? [l, "- Train the staff."] : [l])),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(numbersOf(await reopenedLines(file), "Train the staff")).toEqual(["d)"]);
  });

  it.each([
    ["List Paragraph", "ListParagraph"],
    ["no style of their own", null],
  ] as const)(
    "typed as new item lines starts a list numbered so, where the items have %s",
    async (_, style) => {
      const file = lists(style);
      await runAo(["open", file], {});
      editBody(file, (ls) =>
        ls.flatMap((l) => {
          if (l.includes("Reasons:")) return [l, "- a) Cost.", "- b) Time."];
          if (l.includes("The end.")) return [l, "- (i) First.", "- (ii) Second."];
          return [l];
        }),
      );
      const saved = await runAo(["save", file], {});
      expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
      const lines = await reopenedLines(file);
      expect(numbersOf(lines, "Cost.", "Time.", "First.", "Second.")).toEqual([
        "a)",
        "b)",
        "(i)",
        "(ii)",
      ]);
      // The lists the document had keep their numbers.
      expect(numbersOf(lines, "Open bookings", "Pay the deposit")).toEqual(["a)", "2."]);
    },
  );
});
