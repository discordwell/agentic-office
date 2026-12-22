// A new heading typed with its number where a list numbers the document's headings: the number is the list's, so the
// page never shows it twice, and the save says the number the document gives where that is another.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { atEnd, bare, loanTerms, para } from "./testing/loan-terms.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<{ said: string; now: string[] }> {
  await runAo(["open", file], {});
  editBody(file, edit);
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  return { said: r.text, now: bare(bodyLines(file)) };
}
/** The numbered paragraph with these words, which its line in the contents list is not. */
const paraOf = (file: string, words: string): string =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)]
    .map((m) => m[0])
    .find((x) => x.includes(words) && x.includes("<w:numPr>")) ?? "";

/** A document of headings numbered `text`, "Schedule %1", in the format `fmt`, two of them with a line of words each. */
function numbered(text: string, fmt: string): string {
  const head = (words: string): string =>
    para(words, '<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="6"/></w:numPr>');
  return wordMadeFile(
    "Swimming club.docx",
    [head("Lanes"), para("Four lanes are open."), head("Lockers"), para("Lockers take a coin.")].join(""),
    {
      numbering: {
        abstracts: `<w:abstractNum w:abstractNumId="6"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl></w:abstractNum>`,
        nums: '<w:num w:numId="6"><w:abstractNumId w:val="6"/></w:num>',
      },
    },
  );
}

describe("a new heading typed with the number its list gives it", () => {
  it("has the number once, an appendix and its parts", async () => {
    const file = loanTerms();
    const { said, now } = await saved(
      file,
      atEnd("[page break before] # Appendix B Rules of the store", "## B1 Keys", "The key hangs in the office."),
    );
    expect(now).toContain("[page break before] # ⟨Appendix B⟩ Rules of the store");
    expect(now).toContain("## ⟨B1⟩ Keys");
    expect(said).not.toContain("typed");
    expect(said).toContain('new line "Rules of the store"');
  });

  it("stands over the clauses typed under it", async () => {
    const file = loanTerms();
    const { now } = await saved(
      file,
      atEnd("# Appendix B Rules of the store", "## B1 Keys", "[justified]   - B1.1 The key hangs in the office."),
    );
    expect(now).toContain("[justified]   - ⟨B1.1⟩ The key hangs in the office.");
    expect(now).toContain("## ⟨B1⟩ Keys");
    expect(now).toContain("[page break before] # ⟨Appendix B⟩ Rules of the store");
  });

  for (const [text, fmt, typed, shown] of [
    ["Schedule %1", "decimal", "Schedule 3 Fees", "Schedule 3"],
    ["Schedule %1", "decimal", "SCHEDULE 3: Fees", "Schedule 3"],
    ["Part %1", "upperRoman", "Part III – Fees", "Part III"],
    ["Section %1.", "decimal", "Section 3 Fees", "Section 3."],
    ["%1", "decimal", "3 Fees", "3"],
    ["%1", "upperLetter", "C Fees", "C"],
  ] as const)
    it(`reads "${typed}" as ⟨${shown}⟩`, async () => {
      const { said, now } = await saved(numbered(text, fmt), atEnd(`# ${typed}`, "A year costs forty."));
      expect(now).toContain(`# ⟨${shown}⟩ Fees`);
      expect(said).not.toContain("typed");
    });

  it("says both numbers where the document gives it another", async () => {
    const { said, now } = await saved(numbered("Schedule %1", "decimal"), atEnd("# Schedule 5 Fees"));
    expect(now).toContain("# ⟨Schedule 3⟩ Fees");
    expect(said).toContain("the document numbers this line ⟨Schedule 3⟩, by its place, so the ⟨Schedule 5⟩ typed was put right");
  });

  for (const words of ["10 Downing Street", "A new pool"])
    it(`keeps "${words}" as words`, async () => {
      const fmt = words.startsWith("A") ? "upperLetter" : "decimal";
      const { now } = await saved(numbered("%1", fmt), atEnd(`# ${words}`));
      expect(now).toContain(`# ⟨${words.startsWith("A") ? "C" : "3"}⟩ ${words}`);
    });
});

describe("a new heading between the last section and the first appendix", () => {
  for (const [typed, level] of [["Insurance", 7], ["5 Insurance", 7], ["Appendix A Insurance", 8]] as const)
    it(`goes on in the list of ${level === 7 ? "the sections" : "the appendices"}, typed "${typed}"`, async () => {
      const file = loanTerms();
      const { now } = await saved(file, inserted("⟨4.1⟩ ", `# ${typed}`));
      expect(paraOf(file, "Insurance")).toContain(`<w:ilvl w:val="0"/><w:numId w:val="${level}"/>`);
      expect(now.filter((l) => l.endsWith("⟩ Insurance"))).toHaveLength(1);
      expect(now.some((l) => l.includes(level === 7 ? "# ⟨5⟩ Insurance" : "# ⟨Appendix A⟩ Insurance"))).toBe(true);
    });
});
