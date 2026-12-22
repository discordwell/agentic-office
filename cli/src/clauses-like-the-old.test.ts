// A new part written as the folder shows the old ones comes out like them. A clause typed "- B1.1 …" looks as the
// document's clauses of its level do and stands at their indent, and a plain line looks as the document's text does:
// never as the line set by hand over a contents list, nor as a title.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { atEnd, bare, loanTerms, para } from "./testing/loan-terms.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The markup of the paragraph that holds these words, as it is now: without the look a tracked change records. */
const paraOf = (file: string, words: string): string =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)]
    .map((m) => m[0].replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/gu, ""))
    .find((x) => x.includes(words)) ?? "";

const RULES = [
  "[page break before] # Rules of the store",
  "## B1 Keys",
  "[justified]   - B1.1 The key hangs in the office.",
  "[justified]   - B1.2 Nobody lends it on.",
  "## B2 Damp",
  "[justified]   - B2.1 The window is shut at night.",
];
const NEW = ["The key hangs in the office.", "Nobody lends it on.", "The window is shut at night."];

describe("a new part's clauses, typed as the folder shows the old ones", () => {
  for (const track of [[], ["--track"]])
    it(`look as the old clauses of their level${track.length > 0 ? ", tracked" : ""}`, async () => {
      const file = loanTerms();
      await runAo(["open", file, ...track], {});
      expect(bare(bodyLines(file))).toContain("[justified]   - ⟨3.1⟩ No rent is asked.");
      editBody(file, atEnd(...RULES));
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      expect(saved.text).not.toContain("took look words you did not write");
      const now = bare(bodyLines(file));
      expect(now).toContain("[justified]   - ⟨B1.1⟩ The key hangs in the office.");
      expect(now).toContain("[justified]   - ⟨B1.2⟩ Nobody lends it on.");
      expect(now).toContain("[justified]   - ⟨B2.1⟩ The window is shut at night.");
      for (const words of NEW) {
        expect(paraOf(file, words)).toContain('<w:jc w:val="both"/>');
        expect(paraOf(file, words)).not.toMatch(/<w:sz |<w:spacing |<w:pStyle /u);
      }
    });

  it("stand at their indent under an old heading whose list has no clauses yet", async () => {
    const file = loanTerms();
    await runAo(["open", file], {});
    editBody(file, inserted("⟨A1⟩ Strings", "[justified]   - A1.1 Each string is wound by hand."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const made = paraOf(file, "Each string is wound by hand.");
    expect(made).toContain('<w:numPr><w:ilvl w:val="2"/><w:numId w:val="8"/></w:numPr>');
    expect(made).not.toMatch(/<w:sz |<w:spacing /u);
    const level = /<w:lvl w:ilvl="2">[\s\S]*?<\/w:lvl>/u.exec(
      partText(file, "/word/numbering.xml").split('w:abstractNumId="8"')[1] ?? "",
    )?.[0];
    expect(level).toContain('<w:lvlText w:val="%1%2.%3"/>');
    expect(level).toContain('<w:ind w:left="567" w:hanging="567"/>');
  });
});

describe("a line with no tag", () => {
  it("is the text's own style where the contents list has more lines than the text has plain ones", async () => {
    const file = loanTerms("lines");
    await runAo(["open", file], {});
    const lines = bare(bodyLines(file));
    expect(lines).toContain("Four cellos and two violas.");
    expect(lines.some((l) => l.startsWith("[TOC 1 · tabs "))).toBe(true);
    editBody(file, atEnd(...RULES, "The store is behind the hall."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    for (const words of [...NEW, "The store is behind the hall."])
      expect(paraOf(file, words)).not.toContain("<w:pStyle ");
    expect(bare(bodyLines(file))).toContain("The store is behind the hall.");
  });
});

describe("a new plain line in a document whose clauses are all numbered", () => {
  const lineIn = async (file: string): Promise<string> => {
    await runAo(["open", file], {});
    editBody(file, atEnd("# Rules of the store", "The store is behind the hall."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    return paraOf(file, "The store is behind the hall.");
  };

  it("takes nothing of the line set by hand over the contents list", async () => {
    expect(await lineIn(loanTerms())).not.toMatch(/<w:sz |<w:spacing /u);
  });

  it("takes nothing of a title set by hand", async () => {
    const title =
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>Loan terms</w:t></w:r></w:p>';
    const item = (s: string): string => para(s, '<w:pStyle w:val="ListNumber"/>');
    const file = wordFile(
      "Short terms.docx",
      `${title}${para("Loan", '<w:pStyle w:val="Heading1"/>')}${item("One school year.")}${item("No rent is asked.")}`,
    );
    expect(await lineIn(file)).not.toMatch(/<w:sz |<w:jc /u);
  });
});
