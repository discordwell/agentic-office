// A save that rebuilds a table of contents lists what the table itself held: the kinds of paragraph it had entries
// for, a new one's too, and none it left out, though its switches would collect them: clauses whose whole text is in
// a heading style, the lines people sign on. Its numbers are written as it wrote them, and a table whose numbers are
// not those the file's lists give is left as it is, with a line that says so. So is one whose field ends above lines
// that go on listing its headings: an update would list them twice.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { PAGE_BREAK, para, toc, withTocStyles, WORD_TOC, writtenEntries } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const LEVELS = [
  ["YardHead", "%1."],
  ["YardText", "%1.%2"],
] as const;
const lvl = ([id, text]: (typeof LEVELS)[number], k: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`;
const style = (id: string, name: string, based: string, pPr: string): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="${based}"/><w:pPr>${pPr}</w:pPr></w:style>`;
const numbered = (k: number, outline: string): string =>
  `<w:numPr><w:ilvl w:val="${k}"/><w:numId w:val="7"/></w:numPr>${outline}`;

const HEADS = ["Berths", "Lifting", "Storage", "Payment", "Notices"];
const entry = (number: string, words: string): string =>
  `${number}</w:t><w:tab/><w:t xml:space="preserve">${words}`;

/**
 * Yard rules: headings numbered 1. to 5. in "YardHead", a clause under each in "Yard Text", both with outline levels,
 * signed in "Signed", which takes the headings' level; its table of contents reading `entries` under `instr`, its
 * field ending in the entry `end`.
 */
function yardRules(entries: readonly string[], instr = WORD_TOC, outline = true, end = entries.length): string {
  const file = withTocStyles(
    wordMadeFile(
      "Yard rules.docx",
      [
        toc(entries.slice(0, end).map((e) => [1, e, "2"] as const), instr),
        ...entries.slice(end).map((e) => para(`${e}</w:t><w:tab/><w:t>2`, "TOC1")),
        PAGE_BREAK,
        ...HEADS.flatMap((h) => [para(h, "YardHead"), para(`The yard sees to ${h}.`, "YardText")]),
        para("Signed for the yard", "Signed"),
        para("Name and date:"),
      ].join(""),
      {
        numbering: {
          abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVELS.map(lvl).join("")}</w:abstractNum>`,
          nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
        },
      },
    ),
  );
  const level = (k: number): string => (outline ? `<w:outlineLvl w:val="${k}"/>` : "");
  withStyles(
    file,
    style("YardHead", "YardHead", "Normal", numbered(0, level(0))) +
      style("YardText", "Yard Text", "Normal", numbered(1, level(1))) +
      style("Signed", "Signed", "YardHead", '<w:numPr><w:numId w:val="0"/></w:numPr>'),
  );
  return file;
}

/** The yard rules with a rule put in before Payment, saved: what the save said. */
async function withKeys(file: string, ...args: string[]): Promise<string> {
  await runAo(["open", file, ...args], {});
  const heading = bodyLines(file).find((l) => l.endsWith("⟨3.⟩ Storage")) ?? "";
  const clause = bodyLines(file).find((l) => l.endsWith("The yard sees to Storage.")) ?? "";
  const bare = (l: string): string => l.replace(/^\{\w+\} /u, "").replace(/⟨[^⟩]*⟩ /u, "");
  const added = [
    bare(heading).replace("Storage", "Keys"),
    bare(clause).replace("The yard sees to Storage.", "A key is signed for."),
  ];
  editBody(file, inserted("The yard sees to Storage.", ...added));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
const AFTER = ["Berths", "Lifting", "Storage", "Keys", "Payment", "Notices"];

describe("a table of contents a save rebuilds", () => {
  for (const args of [[], ["--track"]])
    it(`takes in no clause and no line to sign on that it had no entry for${args.length > 0 ? ", tracked" : ""}`, async () => {
      const file = yardRules(HEADS.map((h, k) => entry(`${k + 1}.`, h)));
      await withKeys(file, ...args);
      expect(writtenEntries(file)).toEqual(AFTER.map((h, k) => `1 ${k + 1}.⇥${h}⇥2`));
    });

  it("keeps the entries of headings its switches do not collect, and takes a new one of their kind", async () => {
    const file = yardRules(
      HEADS.map((h, k) => entry(`${k + 1}.`, h)),
      ' TOC \\o "1-3" \\h \\z ',
      false,
    );
    await withKeys(file);
    expect(writtenEntries(file)).toEqual(AFTER.map((h, k) => `1 ${k + 1}.⇥${h}⇥2`));
  });

  it("writes its numbers as it wrote them, with no full stop or none at all", async () => {
    const bare = yardRules(HEADS.map((h, k) => entry(`${k + 1}`, h)));
    await withKeys(bare);
    expect(writtenEntries(bare)).toEqual(AFTER.map((h, k) => `1 ${k + 1}⇥${h}⇥2`));
    const plain = yardRules(HEADS);
    await withKeys(plain);
    expect(writtenEntries(plain)).toEqual(AFTER.map((h) => `1 ${h}⇥2`));
  });

  it("is left as it is, and said to be, where its numbers are not those the lists give", async () => {
    const file = yardRules(HEADS.map((h, k) => entry(`${k + 11}.`, h)));
    const before = /<w:p>(?:(?!<w:br w:type="page")[\s\S])*/u.exec(mainXml(file))?.[0];
    const said = await withKeys(file);
    expect(mainXml(file)).toContain(before ?? "none");
    expect(said).toContain(
      'The table of contents was left as it was: it shows "11. Berths" where the file\'s numbering gives "1. Berths". Its entries no longer fit the headings: tell the user to click in it in Word and press F9.',
    );
  });

  it("is left as it is where its field ends in its first entry, the others lines of the text to type over", async () => {
    const entries = HEADS.map((h, k) => entry(`${k + 1}.`, h));
    const file = yardRules(entries, WORD_TOC, true, 1);
    const said = await withKeys(file);
    expect(writtenEntries(file)).toEqual(HEADS.map((h, k) => `1 ${k + 1}.⇥${h}⇥2`));
    expect(said).toContain('write line 4 as "5. Payment"; write line 5 as "6. Notices"');
    const lines = (l: string): string => l.replace(/(⇥|\] )4\.⇥Payment/u, "$15.⇥Payment").replace(/5\.⇥Notices/u, "6.⇥Notices");
    editBody(file, (all) => all.map((l) => (l.includes("[TOC 1") || l.includes("⇥2") ? lines(l) : l)));
    const typed = await runAo(["save", file], {});
    expect(typed.exit, typed.text).toBe(0);
    expect(writtenEntries(file)).toEqual(["1.⇥Berths", "2.⇥Lifting", "3.⇥Storage", "5.⇥Payment", "6.⇥Notices"].map((e) => `1 ${e}⇥2`));
  });
});
