// An item such as "(a)" that starts again does so by a list number of its own, which Word writes with a start for
// every level. It starts its own level again and no other: the clauses above it keep their numbers, in the folder, in
// the table of contents and in the references to them, before a save and after one that puts a clause in.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { entriesOf, fld, PAGE_BREAK, para, run, toc, withTocStyles } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const FORMS = [
  ["decimal", "%1."],
  ["decimal", "%1.%2"],
  ["lowerLetter", "(%3)"],
] as const;
const LEVELS = FORMS.map(
  ([fmt, text], k) =>
    `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`,
).join("");
const STARTS = FORMS.map(
  (_, k) => `<w:lvlOverride w:ilvl="${k}"><w:startOverride w:val="1"/></w:lvlOverride>`,
).join("");

const item = (runs: string, num: number, level: number, style = "Normal"): string =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${num}"/></w:numPr></w:pPr>${runs}</w:p>`;
const heading = (words: string): string => item(run(words), 7, 0, "Heading1");
const HEADS = ["Berths", "Lifting", "Storage", "Payment", "Notices"];

/** Crane rules: five numbered headings with their table of contents, and two lists (a), (b), the later its own. */
const craneRules = (): string =>
  withTocStyles(
    wordMadeFile(
      "Crane rules.docx",
      [
        toc(HEADS.map((h, k) => [1, `${k + 1}.</w:t><w:tab/><w:t>${h}`, "2"] as const)),
        PAGE_BREAK,
        heading("Berths"),
        para("A berth is let for:"),
        item(run("a season; or"), 7, 2),
        item(run("a week."), 7, 2),
        heading("Lifting"),
        para("The crane is worked by:"),
        item(run("the crane keeper; or"), 8, 2),
        item(run("a person the crane keeper names."), 7, 2),
        heading("Storage"),
        item(`<w:bookmarkStart w:id="1" w:name="_Ref4"/>${run("Payment")}<w:bookmarkEnd w:id="1"/>`, 7, 0, "Heading1"),
        heading("Notices"),
        `<w:p>${run("A bill is paid as clause ")}${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF _Ref4 \\r \\h </w:instrText></w:r>${fld("separate")}${run("4")}${fld("end")}${run(" says.")}</w:p>`,
      ].join(""),
      {
        numbering: {
          abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVELS}</w:abstractNum>`,
          nums: `<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num><w:num w:numId="8"><w:abstractNumId w:val="7"/>${STARTS}</w:num>`,
        },
      },
    ),
  );

const own = (file: string): string[] => bodyLines(file).filter((l) => !/^\s*↳/u.test(l));
/** The number and words of each item, in reading order. */
const items = (file: string): string[] =>
  own(file).flatMap((l) => {
    const m = /⟨([^⟩]*)⟩ (\S+)/u.exec(l);
    return m === null ? [] : [`${m[1] ?? ""} ${m[2] ?? ""}`];
  });
const shownRef = (file: string): string | undefined =>
  /⟦field REF[^"⟧]*: "([^"]*)"⟧/u.exec(own(file).join("\n"))?.[1];

describe("an item that starts again by a list number of its own", () => {
  it("leaves the numbers of the clauses above it as they count", async () => {
    const file = craneRules();
    await runAo(["open", file], {});
    expect(items(file)).toEqual([
      "1. Berths",
      "(a) a",
      "(b) a",
      "2. Lifting",
      "(a) the",
      "(b) a",
      "3. Storage",
      "4. Payment",
      "5. Notices",
    ]);
  });

  for (const args of [[], ["--track"]])
    it(`and a clause put in moves them, the contents and the reference on by one${args.length > 0 ? ", tracked" : ""}`, async () => {
      const file = craneRules();
      await runAo(["open", file, ...args], {});
      editBody(file, (lines) => {
        const at = lines.findIndex((l) => l.endsWith("⟩ Lifting"));
        return lines.toSpliced(at, 0, "# Keys", "A key is signed for.");
      });
      const out = await runAo(["save", file], {});
      expect(out.exit, out.text).toBe(0);
      const heads = ["1. Berths", "2. Keys", "3. Lifting", "4. Storage", "5. Payment", "6. Notices"];
      expect(items(file).filter((x) => /^\d/u.test(x))).toEqual(heads);
      expect(entriesOf(own(file)).map((e) => e.split("⇥").slice(0, 2).join(" "))).toEqual(heads);
      expect(shownRef(file)).toBe("5");
    });
});
