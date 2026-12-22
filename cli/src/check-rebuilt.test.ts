// ao check on a file that a script wrote again from an empty document, against the file as it was: the look it lost as
// a whole, in one line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editStyles, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** What ao check says of `now` against `old`, a line a finding. */
async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const ASKED = "Where nobody asked for that, make the changes in a copy of the file as it was, or set each as it was.";

describe("ao check on a file written again from an empty document", () => {
  it("names a Word file's paper, margins, typeface and bare tables in one line, and the typeface only where the file is not the one that was changed", async () => {
    const file = (made: string, face: string, size: number, lines: string): string => {
      const row = (...cells: string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c, "Terms")}</w:tc>`).join("")}</w:tr>`;
      const rents = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${lines}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Plot", "Rent")}${row("North", "£240 a year")}</w:tbl>`;
      const at = wordFile("Lettings.docx", para("The orchard is let by the season to one grower.", "Terms") + rents + para("The gate is locked at dusk.", "Terms"), undefined, "Lettings");
      withStyles(at, `<w:style w:type="paragraph" w:styleId="Terms"><w:name w:val="Terms"/><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="${size * 2}"/></w:rPr></w:style>`);
      editStyles(at, (xml) => xml.replace("</cp:", `<dcterms:created xmlns:dcterms="http://purl.org/dc/terms/">${made}</dcterms:created></cp:`), "/docProps/core.xml");
      return at;
    };
    const lined = '<w:tblBorders><w:top w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders>';
    const old = file("2025-03-02T09:14:00Z", "Georgia", 10.5, lined);
    const bare = `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="nil"/>`).join("")}</w:tblBorders>`;
    const again = file("2026-12-22T17:30:00Z", "Calibri", 11, bare);
    editStyles(again, (xml) => xml.replace('w:w="11906" w:h="16838"', 'w:w="12240" w:h="15840"').replace('w:right="1440"', 'w:right="1800"').replace('w:left="1440"', 'w:left="1800"'), "/word/document.xml");
    expect(await findings(again, old)).toEqual([
      `- the file: its look as a whole is another now: Letter pages (A4 before), margins of 2.5/3.2/2.5/3.2 cm from the top round (2.5 before), text in Calibri 11 (Georgia 10.5 before), no lines in its table (there before). ${ASKED}`,
    ]);
    expect(await findings(file("2026-12-22T17:30:00Z", "Calibri", 11, lined), old)).toEqual([expect.stringContaining("text in Calibri 11 (Georgia 10.5 before)")]);
    expect((await findings(file("2025-03-02T09:14:00Z", "Calibri", 11, lined), old)).join()).not.toContain("as a whole");
  });
});
