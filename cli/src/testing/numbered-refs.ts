// A Word file whose clauses Word numbers, 1., 1.1 and (a), with live cross-references between them, for ao's tests.
import { bodyLines } from "./files.ts";
import { fld, run } from "./toc.ts";
import { wordMadeFile } from "./word-notes.ts";
import { mainXml, withStyles } from "./word.ts";

const LEVELS = [
  ["PierHead", "decimal", "%1."],
  ["PierText", "decimal", "%1.%2"],
  ["PierItem", "lowerLetter", "(%3)"],
] as const;
export type Level = (typeof LEVELS)[number][0];
const lvl = ([id, fmt, text]: (typeof LEVELS)[number], k: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`;
const style = (id: string, k: number): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id.replace(/(?<=[a-z])(?=[A-Z])/u, " ")}"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="${k}"/><w:numId w:val="7"/></w:numPr></w:pPr></w:style>`;

/** A paragraph of these runs, plain text or in a style of the numbered levels. */
export const line = (runs: string, id: Level | "Normal" = "Normal"): string =>
  `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr>${runs}</w:p>`;
/** Words that the bookmark `name` holds. */
export const marked = (name: string, words: string): string => {
  const id = Number(name.replace(/\D/gu, ""));
  return `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(words)}<w:bookmarkEnd w:id="${id}"/>`;
};
/** A cross-reference as Word writes one: `code` the bookmark and its switches. */
export const ref = (code: string, shown: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF ${code} \\h </w:instrText></w:r>${fld("separate")}${run(shown)}${fld("end")}`;

export function numberedFile(name: string, lines: readonly string[]): string {
  const file = wordMadeFile(name, lines.join(""), {
    numbering: {
      abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVELS.map(lvl).join("")}</w:abstractNum>`,
      nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
    },
  });
  withStyles(file, LEVELS.map(([id], k) => style(id, k)).join(""));
  return file;
}

/**
 * Rules of a pier: 1. Boats (1.1, 1.2), 2. Swimming (2.1), 3. Fishing (3.1, with (a) and (b)), 4. Lights (4.1, 4.2),
 * 5. Fees (5.1). Fishing, Lights, Fees and 3.1(b) have bookmarks; 1.2, 3.1's (b), 4.2 and 5.1 are what others name.
 */
export const pierRules = (...more: readonly string[]): string =>
  numberedFile("Pier rules.docx", [
    line(run("Boats"), "PierHead"),
    line(`${run("A boat pays as clauses ")}${ref("_Ref103 \\r", "3")}${run(" and ")}${ref("_Ref104 \\r", "4")}${run(" say.")}`, "PierText"),
    line(run("A boat is tied at both ends."), "PierText"),
    line(run("Swimming"), "PierHead"),
    line(`${run("No one swims at night: see clause ")}${ref("_Ref104 \\r", "4")}${run(" for the hours.")}`, "PierText"),
    line(marked("_Ref103", "Fishing"), "PierHead"),
    line(run("A rod may be used:"), "PierText"),
    line(run("from the end; and"), "PierItem"),
    line(marked("_Ref131", "after six."), "PierItem"),
    line(marked("_Ref104", "Lights"), "PierHead"),
    line(run("The lamps are lit at dusk."), "PierText"),
    line(`${run("Rods come in under clause ")}${ref("_Ref131 \\w", "3.1(b)")}${run(" once they are lit.")}`, "PierText"),
    line(marked("_Ref105", "Fees"), "PierHead"),
    line(`${run("A fee is due as clause ")}${ref("_Ref103 \\r", "3")}${run(" asks.")}`, "PierText"),
    ...more,
  ]);

/** What each reference the body's lines show reads, in order. */
export const refsShown = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => !/^\s*↳/u.test(l))
    .flatMap((l) => [...l.matchAll(/⟦field REF[^"⟧]*: "([^"]*)"⟧/gu)].map((m) => m[1] ?? ""));

/** The bookmark each live reference of the body's XML leads to, in order: those a pending deletion holds left out. */
export const refsLead = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:instrText[^>]*> REF (\S+)/gu)].map((m) => m[1] ?? "");
