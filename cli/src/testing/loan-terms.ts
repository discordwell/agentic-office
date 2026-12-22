// A contract as an office writes one, for ao's tests: a title, a "Contents" line set by hand over a contents list, four
// numbered sections whose clauses 1.1, 1.2 are justified lines at the second level, and an appendix numbered by a list of
// its own, "Appendix A" over "A1" and "A2". Its plain lines are few: with `tables`, each part of the appendix is a table
// with an empty line under it, so the "Contents" line is the only plain line with words; without, the contents list has
// more lines than the text has plain ones.
import { toc, withTocStyles } from "./toc.ts";
import { wordMadeFile } from "./word-notes.ts";

const t = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
export const para = (s: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${t(s)}</w:p>`;
const num = (id: number, lvl: number): string =>
  `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${id}"/></w:numPr>`;
const [SECTIONS, APPENDICES] = [7, 8];

const lvl = (k: number, fmt: string, text: string, left: number, suff = ""): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/>${suff}<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${left}"/></w:pPr></w:lvl>`;
const ABSTRACTS =
  `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${lvl(0, "decimal", "%1", 567)}${lvl(1, "decimal", "%1.%2", 567)}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="8"><w:multiLevelType w:val="multilevel"/>${lvl(0, "upperLetter", "Appendix %1", 0, '<w:suff w:val="space"/>')}${lvl(1, "decimal", "%1%2", 851)}</w:abstractNum>`;
const NUMS = [SECTIONS, APPENDICES]
  .map((n) => `<w:num w:numId="${n}"><w:abstractNumId w:val="${n}"/></w:num>`)
  .join("");

export const section = (words: string): string =>
  para(words, `<w:pStyle w:val="Heading1"/>${num(SECTIONS, 0)}`);
export const clause = (words: string): string =>
  para(words, `${num(SECTIONS, 1)}<w:jc w:val="both"/>`);
export const appendix = (words: string): string =>
  para(words, `<w:pStyle w:val="Heading1"/><w:pageBreakBefore/>${num(APPENDICES, 0)}`);
export const part = (words: string): string =>
  para(words, `<w:pStyle w:val="Heading2"/>${num(APPENDICES, 1)}`);

const cell = (s: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(s)}</w:tc>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl><w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>`;

const CONTENTS = `<w:p><w:pPr><w:spacing w:after="240"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>Contents</w:t></w:r></w:p>`;

const PARTS: readonly (readonly [string, readonly (readonly string[])[]])[] = [
  ["Strings", [["Cello", "4"], ["Viola", "2"]]],
  ["Cases", [["Hard case", "5"], ["Soft case", "1"]]],
  ["Bows", [["Cello bow", "4"], ["Viola bow", "3"]]],
  ["Stands", [["Folding", "9"], ["Wooden", "2"]]],
  ["Mutes", [["Rubber", "6"], ["Brass", "1"]]],
  ["Scores", [["Bound", "7"], ["Loose", "8"]]],
];

/** The contract; `lists`: its appendix as six tables, or as two parts of one plain line each. */
export function loanTerms(lists: "tables" | "lines" = "tables"): string {
  const parts =
    lists === "tables"
      ? PARTS.map(([name, rows]) => part(name) + table(["Item", "Number"], ...rows))
      : [
          part("Strings") + para("Four cellos and two violas."),
          part("Cases") + para("Five hard cases and a soft one."),
        ];
  const entries = [
    [1, "1⇥Loan", "2"],
    [1, "2⇥Care", "2"],
    [1, "3⇥Costs", "2"],
    [1, "4⇥Return", "2"],
    [1, "Appendix A⇥Instruments", "3"],
  ] as const;
  return withTocStyles(
    wordMadeFile(
      "Loan terms.docx",
      [
        para("Terms for the loan of instruments", '<w:pStyle w:val="Title"/>'),
        CONTENTS,
        toc(
          entries.map(([l, words, page]) => [l, words.replace("⇥", "</w:t><w:tab/><w:t>"), page]),
          ' TOC \\o "1-1" \\h ',
        ),
        section("Loan"),
        clause("The instruments in Appendix A are lent for one school year."),
        clause("They stay the property of the orchestra."),
        section("Care"),
        clause("Each player keeps the instrument in its case."),
        clause("A broken string is replaced by the player."),
        section("Costs"),
        clause("No rent is asked."),
        section("Return"),
        clause("The instruments come back in the last week of term."),
        appendix("Instruments"),
        ...parts,
      ].join(""),
      { numbering: { abstracts: ABSTRACTS, nums: NUMS } },
    ),
  );
}

/** The lines without their anchors, as an agent reads them. */
export const bare = (lines: readonly string[]): string[] =>
  lines.map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

/** The body with these lines written at its end, above the line that ends it. */
export const atEnd =
  (...added: string[]) =>
  (lines: string[]): string[] => {
    const at = lines.findLastIndex((l) => l.includes("⟦end of the document⟧"));
    if (at < 0) throw new Error("the body has no last line");
    return [...lines.slice(0, at), ...added, ...lines.slice(at)];
  };
