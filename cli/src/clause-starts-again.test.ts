// The clauses of a contract numbered 1. (a) (i) by one list of three levels: Word starts (a) again under each clause.
// The first (a) typed under a new clause, as the folder shows it, with its ⟨ ⟩ or as "- " alone, is the list's own, in
// the old ones' style, and not the first of a list made for it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { atEnd, bare, para } from "./testing/loan-terms.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const LEVELS = [
  ["Term", "decimal", "%1."],
  ["TermPart", "lowerLetter", "(%2)"],
  ["TermPoint", "lowerRoman", "(%3)"],
] as const;
const lvl = ([id, fmt, text]: (typeof LEVELS)[number], k: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${567 * (k + 1)}" w:hanging="567"/></w:pPr></w:lvl>`;
const style = (id: string, name: string, k: number, more: string): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:numPr><w:ilvl w:val="${k}"/><w:numId w:val="7"/></w:numPr>${more}</w:pPr></w:style>`;

const term = (words: string): string => para(words, '<w:pStyle w:val="Term"/>');
const part = (words: string): string => para(words, '<w:pStyle w:val="TermPart"/>');
const point = (words: string): string => para(words, '<w:pStyle w:val="TermPoint"/>');

function tentTerms(): string {
  const file = wordMadeFile(
    "Tent terms.docx",
    [
      para("Every tent is lent on these terms."),
      term("Booking"),
      part("A tent is booked in writing."),
      part("The booking names:"),
      point("the day;"),
      point("the field."),
      term("Return"),
      part("The tent comes back dry."),
      part("The pegs are counted."),
      part("A lost peg is paid for."),
    ].join(""),
    {
      numbering: {
        abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVELS.map(lvl).join("")}</w:abstractNum>`,
        nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
      },
    },
  );
  withStyles(
    file,
    style("Term", "Term", 0, '<w:keepNext/><w:outlineLvl w:val="0"/>') +
      style("TermPart", "Term Part", 1, '<w:jc w:val="both"/>') +
      style("TermPoint", "Term Point", 2, '<w:jc w:val="both"/>'),
  );
  return file;
}

/** The style and the list of its own, null for none, of the paragraph with these words. */
function numbered(file: string, words: string): readonly [string | undefined, string | null] {
  const p =
    [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) => m[0]).find((x) => x.includes(words)) ??
    "";
  return [/<w:pStyle w:val="([^"]*)"/u.exec(p)?.[1], /<w:numId [^>]*>/u.exec(p)?.[0] ?? null];
}

const FORMS = {
  "typed (a)": ["# 3. Weather", "(a)", "(b)", "(i)", "(ii)", "(c)"],
  "typed ⟨(a)⟩": ["# ⟨3.⟩ Weather", "⟨(a)⟩", "⟨(b)⟩", "⟨(i)⟩", "⟨(ii)⟩", "⟨(c)⟩"],
  "with no number": ["# Weather", "", "", "", "", ""],
} as const;
const WORDS = ["No tent stands in a gale.", "The lender may call it back:", "by letter;", "by telephone.", "Rain is no gale."];

describe("the first (a) under a new clause", () => {
  for (const [form, [head, ...numbers]] of Object.entries(FORMS))
    for (const track of form === "typed (a)" ? [[], ["--track"]] : [[]])
      it(`${form} is the clauses' own list's${track.length > 0 ? ", tracked" : ""}`, async () => {
        const file = tentTerms();
        await runAo(["open", file, ...track], {});
        const old = bare(bodyLines(file));
        const lead = (label: string): string =>
          old.find((l) => l.includes(`- ⟨${label}⟩ `))?.split("⟨")[0] ?? "none";
        const [a, i] = [lead("(a)"), lead("(i)")];
        const typed = WORDS.map((w, k) => `${k === 2 || k === 3 ? i : a}${numbers[k] ?? ""} ${w}`.replace("-  ", "- "));
        editBody(file, atEnd(head, ...typed));
        const saved = await runAo(["save", file], {});
        expect(saved.exit, saved.text).toBe(0);
        expect(saved.text).not.toContain("was put right");
        expect(WORDS.map((w) => numbered(file, w))).toEqual([
          ["TermPart", null],
          ["TermPart", null],
          ["TermPoint", null],
          ["TermPoint", null],
          ["TermPart", null],
        ]);
        const now = bare(bodyLines(file)).filter((l) => !l.startsWith("  ↳"));
        const at = now.findIndex((l) => l.endsWith("⟨3.⟩ Weather")) + 1;
        expect(now.slice(at, at + WORDS.length)).toEqual(
          ["(a)", "(b)", "(i)", "(ii)", "(c)"].map((n, k) => `${k === 2 || k === 3 ? i : a}⟨${n}⟩ ${WORDS[k]}`),
        );
      });

  it("typed again after a line of the same clause's own (c) keeps its number", async () => {
    const file = tentTerms();
    await runAo(["open", file], {});
    editBody(file, atEnd("In a gale:", "  - (a) the ropes are doubled;", "  - (b) the poles are held."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const now = bodyLines(file);
    expect(now.find((l) => l.endsWith("the ropes are doubled;"))).toContain("- ⟨(a)⟩ ");
    expect(now.find((l) => l.endsWith("the poles are held."))).toContain("- ⟨(b)⟩ ");
  });

  it("is no item of theirs under a new bullet, whose own items are bullets", async () => {
    const file = tentTerms();
    await runAo(["open", file], {});
    editBody(file, inserted("Every tent is lent on these terms.", "- Shades", "  - green", "  - white"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    for (const l of bodyLines(file).filter((x) => /(?:green|white)$/u.test(x))) expect(l).not.toMatch(/⟨\(/u);
  });
});
