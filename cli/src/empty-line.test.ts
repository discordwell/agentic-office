// An empty line written as the folder shows the document's own, the "[0 pt after] " under each of its tables, is one more
// such paragraph. One it has none like, with no look that shows without words, is left out and named with what to write,
// and the lines around it are saved.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { atEnd, bare, loanTerms } from "./testing/loan-terms.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const PART = (empty: string): string[] => [
  "# Rules of the store",
  "| Key | Held by |",
  "| Front door | Office |",
  "| Store | Teacher |",
  empty,
  "## Damp",
  "[justified] The window is shut at night.",
];
const SPACER = '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>';

describe("an empty line typed under a new table as the folder shows the old ones", () => {
  for (const track of [[], ["--track"]])
    it(`is one more such paragraph${track.length > 0 ? ", tracked" : ""}`, async () => {
      const file = loanTerms();
      await runAo(["open", file, ...track], {});
      const old = bare(bodyLines(file)).filter((l) => l === "[0 pt after] ").length;
      expect(old).toBe(6);
      editBody(file, atEnd(...PART("[0 pt after] ")));
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain("new empty paragraph");
      const now = bare(bodyLines(file)).filter((l) => !l.startsWith("  ↳"));
      expect(now.filter((l) => l === "[0 pt after] ")).toHaveLength(old + 1);
      expect(now[now.findIndex((l) => l.endsWith("⟩ Damp")) - 1]).toBe("[0 pt after] ");
      const added = mainXml(file).split("Teacher")[1]?.split("Damp")[0] ?? "";
      expect(added).toContain('<w:spacing w:after="0"/>');
      if (track.length === 0) expect(added).toContain(SPACER);
    });
});

describe("an empty line the document has none like, with no look an empty paragraph shows", () => {
  it("is left out and named, and the part around it is saved", async () => {
    const file = loanTerms();
    await runAo(["open", file], {});
    editBody(file, atEnd(...PART("[keep with next] ")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("Saved Loan terms.docx");
    const said = /body\.md line (\d+): An empty line spaces nothing[^\n]*give body\.md line (\d+) its space: \[\d+ pt before\] ## Damp/u;
    const [, empty, damp] = said.exec(saved.text) ?? [];
    expect(bodyLines(file)[Number(empty) - 1]).toBe("[keep with next] ");
    expect(bodyLines(file)[Number(damp) - 1]).toMatch(/⟩ Damp$/u);
    const xml = mainXml(file);
    for (const words of ["Rules of the store", "Teacher", "Damp", "The window is shut at night."])
      expect(xml).toContain(words);
    const under = xml.split("</w:tbl>").at(-1)?.split("Damp")[0] ?? "";
    expect(under.match(/<w:p[ >/]/gu)).toHaveLength(1);
    editBody(file, (lines) => lines.filter((l) => l !== "[keep with next] "));
    expect((await runAo(["save", file], {})).text).not.toContain("empty line");
  });
});
