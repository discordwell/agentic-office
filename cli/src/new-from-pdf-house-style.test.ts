// ao new <file.docx> --from <file.pdf> on a tagged PDF that tags only some of its headings (testing/from-pdf,
// orchard.pdf, its lines in orchard.txt): the report's section headings are in a style of its own, which the PDF
// tags as plain paragraphs, and only its subsections are tagged headings (H2). A section heading, set larger than
// its subsections, comes out above them, and the line under the title that heads nothing is the subtitle.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { fixtureWords, fromPdfFixture } from "./testing/from-pdf.ts";
import { wordFactsOf, wordsOf } from "./testing/pdf-word.ts";

const MS = 120_000;

afterAll(removeCopies);

describe("a Word file from a PDF that tags only its second-level headings", () => {
  let made: { exit: number; text: string };
  let docx: string;
  beforeAll(async () => {
    const source = fromPdfFixture("orchard.pdf");
    docx = source.docx;
    made = await runAo(["new", docx, "--from", source.pdf], { PATH: "" });
  }, MS);

  /** The body's heading lines, their anchors left out. */
  const heads = (): string[] =>
    bodyLines(docx)
      .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""))
      .filter((l) => /^(?:#|\[(?:Title|Subtitle)\])/u.test(l));

  it("places a heading the PDF leaves untagged above the tagged ones set smaller than it", () => {
    expect(made.exit).toBe(0);
    const NAMED = /^(?:Picking|Hands|Crates|Store|Sorting|Dates)$/u;
    expect(heads().filter((l) => NAMED.test(l.replace(/^#+ /u, "")))).toEqual([
      "# Picking",
      "## Hands",
      "## Crates",
      "# Store",
      "## Sorting",
      "# Dates",
    ]);
    const styles = wordFactsOf(docx).paragraphs.flatMap((p) => (NAMED.test(p.text) ? [p.style] : []));
    expect(styles).toEqual(["Heading1", "Heading2", "Heading2", "Heading1", "Heading2", "Heading1"]);
  });

  it("writes the line under the title, which heads nothing, as the subtitle in the PDF's look", () => {
    expect(heads().slice(0, 3)).toEqual([
      "[Title] Halewick Orchard: the season",
      "[Subtitle] Notes for the growers’ evening",
      "# Picking",
    ]);
    expect(made.text.split("\n")[0]).toBe(
      "orchard.docx: made from orchard.pdf (1 page): a title and subtitle, 6 headings, 6 paragraphs, no lists.",
    );
    expect(readFileSync(join(`${docx}.ao`, "styles.md"), "utf8")).toMatch(/^\[Subtitle\] +Calibri 14 · colour 595959/mu);
  });

  it("holds the report's words once, in order", () => {
    expect(wordFactsOf(docx).paragraphs.flatMap((p) => wordsOf(p.text))).toEqual(fixtureWords("orchard.txt"));
  });
});
