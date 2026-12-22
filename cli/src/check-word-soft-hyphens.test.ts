// ao check on a Word file whose text holds soft hyphens as characters, which Word shows in the middle of a line: named
// once, and not where Word's own mark stands or where the old file had them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const p = (runs: string): string => `<w:p><w:r>${runs}</w:r></w:p>`;
const t = (words: string): string => `<w:t xml:space="preserve">${words}</w:t>`;

it("names words that hold a soft hyphen as a character, and not Word's own mark or those of the old file", async () => {
  const typed = wordFile("Moorings.docx", p(t("The mooring super\u00adinten\u00addent keeps the har&#xAD;bour book.")));
  const line = '- the text: "superintendent", "harbour" hold a soft hyphen as a character (U+00AD), which Word shows as a hyphen in the middle of a line too. Write Word\'s own mark in its place, <w:softHyphen/> between two w:t of the run, or take it out.';
  expect(await findings(typed)).toEqual([line]);
  expect(await findings(typed, wordFile("Old.docx", p(t("The harbour book."))))).toContain(line);
  expect(await findings(typed, copied(typed, "was.docx"))).toEqual([]);
  expect(await findings(wordFile("Marked.docx", p(`${t("The super")}<w:softHyphen/>${t("intendent keeps the harbour book.")}`)))).toEqual([]);
});
