// A section break written under tracking inside a section that has its own footer, after a cover that shows none.
// The end line keeps its "own footer", so the part after the break takes a copy (section-break-links.test.ts). Word
// tracks no header or footer reference, so what Reject leaves depends on which part holds the copy: rejecting the
// break takes its section properties away, and the section's own must then name the footer it named before. So the
// copy goes to the break while its mark is a pending insertion.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import {
  bodyLines,
  editBody,
  inserted,
  removeCopies,
} from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const FOOTER = '<w:footerReference w:type="default" r:id="rIdF1"/>';
const LAST = `<w:sectPr>${FOOTER}${SETUP}</w:sectPr>`;

/** A cover with no footer, then a body section whose footer is its own. */
const survey = (): string =>
  wordFileWithParts(
    "Survey.docx",
    `<w:p><w:pPr><w:sectPr>${SETUP}</w:sectPr></w:pPr><w:r><w:t>Reedbed survey</w:t></w:r></w:p>${para("Method.")}${para("Three visits were made.")}${para("Results.")}${LAST}`,
    [
      {
        id: "rIdF1",
        file: "footer-survey.xml",
        kind: "footer",
        blocks: para("Reedbed survey 2031"),
      },
    ],
  );

const sections = (file: string): string[] =>
  mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
/** The words of the footer each section shows: its own, or the nearest one's before it. */
function footers(file: string): string[] {
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  let shown = "";
  return sections(file).map((s) => {
    const id = /<w:footerReference w:type="default" r:id="([^"]+)"/u.exec(
      s,
    )?.[1];
    const target = new RegExp(
      `Id="${id ?? "-"}"[^>]*Target="([^"]+)"`,
      "u",
    ).exec(rels)?.[1];
    if (target !== undefined)
      shown = [
        ...mainXml(file, `/word/${target}`).matchAll(
          /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu,
        ),
      ]
        .map((m) => m[1] ?? "")
        .join("");
    return shown;
  });
}

const hfLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")
    .split("\n")
    .filter((l) => l !== "")
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

async function broken(
  file: string,
  track = true,
): Promise<{ exit: number; text: string }> {
  await runAo(["open", file], {});
  const end =
    bodyLines(file).find((l) => l.includes("end of the document")) ?? "";
  expect(end).toMatch(/· own footer\] ⟦end of the document⟧$/u);
  editBody(
    file,
    inserted("Three visits were made.", "⟦section break · next page⟧"),
  );
  return runAo(track ? ["save", file, "--track"] : ["save", file], {});
}

describe("a tracked section break inside a section with its own footer", () => {
  it("is saved, the copy in the break's own properties and the footer the section named still in the section's", async () => {
    const file = survey();
    const saved = await broken(file);
    expect(saved.exit, saved.text).toBe(0);
    const [, added, last] = sections(file);
    expect(sections(file)).toHaveLength(3);
    expect(footers(file)).toEqual([
      "",
      "Reedbed survey 2031",
      "Reedbed survey 2031",
    ]);
    // Reject takes the inserted mark and its section properties away: what is left is the file's own, as it was.
    expect(last).toBe(LAST);
    expect(mainXml(file)).toMatch(
      /<w:pPr><w:rPr><w:ins [^>]*\/><\/w:rPr><w:sectPr><w:footerReference w:type="default" r:id="(?!rIdF1")[^"]+"\/>/u,
    );
    expect(added).not.toContain('r:id="rIdF1"');
    expect(hfLines(file)).toEqual([
      "[section 2 · footer] Reedbed survey 2031",
      "[section 3 · footer] Reedbed survey 2031",
    ]);
  });

  it("without tracking, as before: the break keeps the section's footer and the part after it takes the copy", async () => {
    const file = survey();
    const saved = await broken(file, false);
    expect(saved.exit, saved.text).toBe(0);
    const [, added, last] = sections(file);
    expect(added).toContain(FOOTER);
    expect(last).not.toContain(FOOTER);
    expect(footers(file)).toEqual([
      "",
      "Reedbed survey 2031",
      "Reedbed survey 2031",
    ]);
  });
});
