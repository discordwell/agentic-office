// header-footer.md lists the headers and footers a section draws, and only those. Word draws a first-page header or
// footer only in a section with Different First Page (w:titlePg), an even-page one only under Different Odd & Even
// Pages (w:evenAndOddHeaders in settings), ISO 29500 §17.10.5 and §17.10.1. Word keeps the parts and the section's
// references when either is turned off, so a file it writes can name a first-page or even-page part no page shows.
import { chmodSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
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
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const part = (id: string, file: string, kind: "header" | "footer", text: string): StoryPart => ({
  id,
  file,
  kind,
  blocks: para(text),
});
/** The references in the order Word writes them: even, default, then first. */
const SIX =
  '<w:headerReference w:type="even" r:id="rIdH1"/><w:headerReference w:type="default" r:id="rIdH2"/><w:footerReference w:type="even" r:id="rIdF1"/><w:footerReference w:type="default" r:id="rIdF2"/><w:headerReference w:type="first" r:id="rIdH3"/><w:footerReference w:type="first" r:id="rIdF3"/>';
const SIX_PARTS = [
  part("rIdH1", "header1.xml", "header", "Even header"),
  part("rIdH2", "header2.xml", "header", "Default header"),
  part("rIdF1", "footer1.xml", "footer", "Even footer"),
  part("rIdF2", "footer2.xml", "footer", "Default footer"),
  part("rIdH3", "header3.xml", "header", "First header"),
  part("rIdF3", "footer3.xml", "footer", "First footer"),
];
/** One section naming all six; `titlePg`: Different First Page on. */
const sixRefs = (titlePg: boolean): string =>
  wordFileWithParts(
    "Report.docx",
    `${para("Body one.")}${para("Body two.")}<w:sectPr>${SIX}${SETUP}${titlePg ? "<w:titlePg/>" : ""}</w:sectPr>`,
    SIX_PARTS,
  );

/** The file with Different Odd & Even Pages on in its settings, where Word writes it, after the default tab stop. */
function evenAndOdd(file: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const settings = "/word/settings.xml" as PartName;
  const read = partXml(opened.doc, settings);
  const text = (read?.ok === true ? read.xml.text : "").replace(
    /(<w:defaultTabStop [^>]*\/>)/u,
    "$1<w:evenAndOddHeaders/>",
  );
  const r = replaceParts(opened.doc, [{ part: settings, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
/** header-footer.md's lines without their anchors. */
const hfLines = (file: string): string[] =>
  existsSync(hfPath(file))
    ? readFileSync(hfPath(file), "utf8")
        .split("\n")
        .filter((l) => l !== "")
        .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""))
    : [];

describe("header-footer.md", () => {
  it("leaves out the first-page and even-page parts a section names but does not draw, and an edit of what it draws saves", async () => {
    const file = sixRefs(false);
    await runAo(["open", file], {});
    expect(hfLines(file)).toEqual([
      "[section 1 · header] Default header",
      "[section 1 · footer] Default footer",
    ]);
    chmodSync(hfPath(file), 0o644);
    const text = readFileSync(hfPath(file), "utf8");
    writeFileSync(hfPath(file), text.replace("Default footer", "Default footer, page 1"));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    // A part's words across its runs: an edit inside a line is written as runs of its own.
    const words = (part: string): string =>
      mainXml(file, part)
        .replace(/<[^>]+>/gu, "")
        .trim();
    expect(words("/word/footer2.xml")).toBe("Default footer, page 1");
    expect(words("/word/footer1.xml")).toBe("Even footer");
  });

  it("lists every part when the section draws a first page and the document even pages", async () => {
    const file = sixRefs(true);
    evenAndOdd(file);
    await runAo(["open", file], {});
    expect(hfLines(file).toSorted()).toEqual(
      [
        "[section 1 · even-page header] Even header",
        "[section 1 · header] Default header",
        "[section 1 · first-page header] First header",
        "[section 1 · even-page footer] Even footer",
        "[section 1 · footer] Default footer",
        "[section 1 · first-page footer] First footer",
      ].toSorted(),
    );
  });

  it("names a first-page footer for the section that draws it from the section before, not the one that names it", async () => {
    // Section 1 names a first-page footer without Different First Page; section 2 has it and names none, so its
    // first page shows section 1's (Same as Previous).
    const file = wordFileWithParts(
      "Two.docx",
      `${para("Cover.")}<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rIdF2"/><w:footerReference w:type="first" r:id="rIdF3"/>${SETUP}</w:sectPr></w:pPr><w:r><w:t>End of cover.</w:t></w:r></w:p>${para("Body.")}<w:sectPr>${SETUP}<w:titlePg/></w:sectPr>`,
      [
        part("rIdF2", "footer2.xml", "footer", "Default footer"),
        part("rIdF3", "footer3.xml", "footer", "First footer"),
      ],
    );
    await runAo(["open", file], {});
    expect(hfLines(file)).toEqual([
      "[sections 1, 2 · footer] Default footer",
      "[section 2 · first-page footer] First footer",
    ]);
  });
});
