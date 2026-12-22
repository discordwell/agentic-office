// A contents list typed by hand, plain lines or links with no field around them, is brought to the headings by no
// save and by no update in Word. A save that changes the headings and leaves its lines says which to write and as
// what; one that wrote them too, or that changed no heading, says nothing.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEADS = ["Boats", "Nets", "Oars", "Bait"];
const BY_HAND = "is typed by hand";

/** Rules of a fishing club with a typed list of its four rules, links to their bookmarks or plain, over them. */
function clubRules(auto: boolean): string {
  const entry = (words: string, k: number): string =>
    auto
      ? `<w:p><w:hyperlink w:anchor="_Rule${k}">${run(`${k + 1}.`)}<w:r><w:tab/></w:r>${run(words)}<w:r><w:tab/></w:r>${run("2")}</w:hyperlink></w:p>`
      : `<w:p>${run(`${k + 1} ${words}`)}</w:p>`;
  const heading = (words: string, k: number): string =>
    `<w:p><w:pPr><w:pStyle w:val="${auto ? "ClubRule" : "Heading1"}"/></w:pPr><w:bookmarkStart w:id="${k}" w:name="_Rule${k}"/>${run(auto ? words : `${k + 1}. ${words}`)}<w:bookmarkEnd w:id="${k}"/></w:p>`;
  const file = wordMadeFile(
    "Club rules.docx",
    [
      para("Contents"),
      ...HEADS.map(entry),
      ...HEADS.flatMap((words, k) => [heading(words, k), para(`${words} are kept in the shed.`)]),
    ].join(""),
    {
      numbering: {
        abstracts:
          '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="ClubRule"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
        nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
      },
    },
  );
  withStyles(
    file,
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="ClubRule"><w:name w:val="Club Rule"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  );
  return file;
}

async function saved(file: string, edit: (lines: string[]) => string[], ...args: string[]): Promise<string> {
  await runAo(["open", file, ...args], {});
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text.split("\n").find((l) => l.includes(BY_HAND)) ?? "";
}

const bare = (line: string): string => line.replace(/^\{\w+\} /u, "").replace(/⟨[^⟩]*⟩ /u, "");

/** A rule on keys put in before the one on oars, the rules after it given the next numbers where those are typed. */
function withKeys(lines: readonly string[]): string[] {
  const at = lines.findIndex((l) => /(?:⟨3\.⟩|# 3\.) Oars$/u.test(l));
  const after = lines
    .slice(at)
    .map((l) => l.replace(/# (\d)\. /u, (_, n: string) => `# ${Number(n) + 1}. `));
  return [...lines.slice(0, at), bare(lines[at] ?? "").replace("Oars", "Keys"), "A key is signed for.", ...after];
}

describe("a contents list typed by hand", () => {
  for (const args of [[], ["--track"]]) {
    const how = args.length > 0 ? ", tracked" : "";
    it(`of links to numbered headings: a save that adds one says what to write${how}`, async () => {
      expect(await saved(clubRules(true), withKeys, ...args)).toBe(
        'The contents list in body.md is typed by hand, so no save and no update in Word brings it to the headings: add "3. Keys" after line 3; write line 4 as "4. Oars"; write line 5 as "5. Bait".',
      );
    });
    it(`of plain lines over typed numbers: the same, in the form its lines have${how}`, async () => {
      expect(await saved(clubRules(false), withKeys, ...args)).toContain(
        ': add "3 Keys" after line 3; write line 4 as "4 Oars"; write line 5 as "5 Bait".',
      );
    });
  }

  it("says which line goes with a heading that went", async () => {
    const without = (lines: string[]): string[] => lines.filter((l) => !/ Nets(?: are|$)/u.test(l) || l.includes("⇥"));
    expect(await saved(clubRules(true), without)).toContain(
      ': take out line 3, "2. Nets"; write line 4 as "2. Oars"; write line 5 as "3. Bait".',
    );
  });

  it("is not spoken of where the save wrote its lines too, or changed no heading", async () => {
    const whole = (lines: string[]): string[] => {
      const all = withKeys(lines);
      const at = all.findIndex((l) => l.endsWith("} 3 Oars"));
      const next = all.slice(at).map((l) => l.replace(/\} (\d) /u, (_, n: string) => `} ${Number(n) + 1} `));
      return [...all.slice(0, at), "3 Keys", ...next];
    };
    expect(await saved(clubRules(false), whole)).toBe("");
    const words = (lines: string[]): string[] => lines.map((l) => l.replace("Bait are kept", "Bait is kept"));
    expect(await saved(clubRules(true), words)).toBe("");
  });

  it("is not seen in a form that stands twice in the file", async () => {
    const form = [para("Berth form", "Heading1"), ...["Name of the boat", "Length over all", "Berth asked for", "Signed by"].map((l) => para(l))].join("");
    const longer = (lines: string[]): string[] => lines.map((l, k) => (k > 5 ? l.replace("Length over all", "Length at the waterline") : l));
    expect(await saved(wordFile("Berths.docx", form + form), longer)).toBe("");
  });
});
