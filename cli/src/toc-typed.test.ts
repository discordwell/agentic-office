// What is typed over a table of contents that a save writes from the headings asks for what the save does anyway: the
// save takes it as that, says so, and writes the rest of the edits. So a new clause whose entry was typed by hand, the
// later numbers with it, is saved with the list as the headings have it, tracked where changes are; the entries typed
// over alone bring a list that is behind up to date; and a list taken out whole goes.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { begin, fld, para, run, toc, withTocStyles, writtenEntries } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEADS = ["Supply", "Price", "Ending"] as const;
const NUMBERING = {
  abstracts:
    '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Clause"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
  nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
};

/** Terms of three clauses under a table of contents of `entries`, its field closed in a paragraph of its own. */
function terms(entries: readonly string[] = HEADS.map((h, k) => `${k + 1}. ${h}`), instr = ' TOC \\o "1-3" \\u '): string {
  const line = (words: string, k: number): string =>
    `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${k === 0 ? begin(instr) : ""}${run(words)}<w:r><w:tab/><w:t>1</w:t></w:r></w:p>`;
  const file = wordMadeFile(
    "Terms.docx",
    [
      para("Contents"),
      ...entries.map(line),
      `<w:p>${fld("end")}</w:p>`,
      ...HEADS.flatMap((h) => [para(h, "Clause"), para(`Words on ${h}.`)]),
    ].join(""),
    { numbering: NUMBERING },
  );
  withStyles(
    file,
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  );
  return withTocStyles(file);
}

const bare = (line: string): string => line.replace(/^\{\w+\} /u, "");
const at = (lines: readonly string[], words: string): number => lines.findIndex((l) => l.includes(words));
/** A clause on delivery put in above the one on price. */
const withClause = (lines: string[]): string[] => {
  const k = lines.findIndex((l) => l.endsWith("⟩ Price"));
  return lines.toSpliced(k, 0, bare(lines[k] ?? "").replace("Price", "Delivery"), "Words on delivery.");
};
/** Its entry typed above Price's, and the numbers after it one up, as a person would write the list by hand. */
const byHand = (lines: string[]): string[] => {
  const k = at(lines, "2. Price");
  const added = bare(lines[k] ?? "").replace("Price", "Delivery");
  return lines
    .map((l) => l.replace('"2. Price', '"3. Price').replace('"3. Ending', '"4. Ending'))
    .toSpliced(k, 0, added);
};
const WANTED = ["1 1. Supply⇥1", "1 2. Delivery⇥1", "1 3. Price⇥1", "1 4. Ending⇥1"];
const TAKEN = "a save writes the table of contents from the headings, so what was typed there was read as asking for that";

async function saved(
  file: string,
  edit: (lines: string[]) => string[],
  ...how: readonly string[]
): Promise<{ readonly exit: number; readonly text: string }> {
  expect((await runAo(["open", file, ...how], {})).exit).toBe(0);
  editBody(file, edit);
  return runAo(["save", file], {});
}

describe("a new clause whose entry in the table of contents was typed by hand", () => {
  it.each([
    ["with the later numbers one up", byHand],
    ["with each line's anchor lost", (l: string[]) => byHand(l).map((x) => (x.includes("⟦field TOC:") ? bare(x) : x))],
    ["as plain words", (l: string[]) => l.toSpliced(at(l, "2. Price"), 0, "2. Delivery⇥1")],
    ["after the last entry", (l: string[]) => l.toSpliced(at(l, "3. Ending") + 1, 0, bare(l[at(l, "3. Ending")] ?? "").replace("Ending", "Delivery"))],
    ["over an old entry", (l: string[]) => l.map((x) => x.replace('"2. Price', '"2. Delivery'))],
  ])("is saved, the list from the headings: %s", async (_how, typed) => {
    const file = terms();
    const save = await saved(file, (l) => withClause(typed(l)));
    expect(save.exit, save.text).toBe(0);
    expect(writtenEntries(file)).toEqual(WANTED);
    expect(bodyLines(file).some((l) => l.endsWith("⟨2.⟩ Delivery"))).toBe(true);
    expect(save.text.split(TAKEN)).toHaveLength(2);
  });

  it("is saved with the list's change tracked too", async () => {
    const file = terms();
    const save = await saved(file, (l) => withClause(byHand(l)), "--track");
    expect(save.exit, save.text).toBe(0);
    expect(writtenEntries(file)).toEqual(WANTED);
    expect(mainXml(file)).toMatch(/<w:delText[^>]*>2(?:\.)?<\/w:delText>/u);
    expect(save.text).toContain(TAKEN);
  });
});

it("entries typed over alone bring a list behind the headings up to date, which ao undo takes back", async () => {
  const file = terms(["1. Supply", "2. Costs"]);
  const was = mainXml(file);
  const save = await saved(file, (lines) => lines.map((l) => l.replace('"2. Costs', '"2. Price')));
  expect(save.exit, save.text).toBe(0);
  // No old entry gives the page of a heading the list left out.
  expect(writtenEntries(file)).toEqual(["1 1. Supply⇥1", "1 2. Price", "1 3. Ending"]);
  expect((await runAo(["undo", file], {})).exit).toBe(0);
  expect(mainXml(file)).toBe(was);
});

it("a sentence typed among a list's lines stands after the list", async () => {
  const file = terms();
  const save = await saved(file, (l) => l.toSpliced(at(l, "3. Ending") + 1, 0, "The parties signed in May."));
  expect(save.exit, save.text).toBe(0);
  const lines = bodyLines(file);
  const k = at(lines, "The parties signed in May.");
  expect(lines[k - 1]).toMatch(/⟦field TOC⟧$/u);
  expect(lines[k + 1]).toMatch(/⟩ Supply$/u);
  expect(writtenEntries(file)).toEqual(["1 1. Supply⇥1", "1 2. Price⇥1", "1 3. Ending⇥1"]);
});

it("a paragraph typed under a list whose entries are set in a text style is kept", async () => {
  const file = withTocStyles(
    wordFile(
      "Plain.docx",
      [
        para("Contents"),
        toc([
          [1, "Summary", "1"],
          [1, "Costs", "1"],
        ]).replaceAll('w:val="TOC1"', 'w:val="ClearText"'),
        para("Summary", "Heading1"),
        para("Words."),
        para("Costs", "Heading1"),
      ].join(""),
    ),
  );
  withStyles(
    file,
    '<w:style w:type="paragraph" w:styleId="ClearText"><w:name w:val="Clear Text"/><w:basedOn w:val="Normal"/></w:style>',
  );
  const save = await saved(file, (l) => l.toSpliced(at(l, "Costs⇥1") + 1, 0, "[Clear Text] The figures are in pounds."));
  expect(save.exit, save.text).toBe(0);
  expect(bodyLines(file).some((l) => l.endsWith("The figures are in pounds."))).toBe(true);
});

it("a list taken out whole goes", async () => {
  const file = terms();
  const save = await saved(file, (lines) => lines.filter((l) => !l.includes("⟦field TOC")));
  expect(save.exit, save.text).toBe(0);
  expect(mainXml(file)).not.toContain("TOC \\o");
});
