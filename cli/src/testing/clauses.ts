// A contract for ao's tests whose clauses are numbered by their paragraph style alone, as "Clause 1:" or "1.", with
// a style of its own for the words of its tables' cells.
import { withStyles } from "./word.ts";
import { wordMadeFile } from "./word-notes.ts";
import { para } from "./lists.ts";

/** The list of the clauses' style. */
const CLAUSES = 7;

export const clause = (words: string): string => para(words, '<w:pStyle w:val="Clause"/>');
export const cellText = (words: string): string => para(words, '<w:pStyle w:val="CellText"/>');

/** A table of rows of cells, each its paragraphs' XML. */
export const table = (...rows: readonly (readonly string[])[]): string => {
  const cell = (p: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4500"/>'.repeat(rows[0]?.length ?? 0)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
};

const level = (k: number, fmt: string, text: string): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (k + 1)}" w:hanging="720"/></w:pPr></w:lvl>`;

/** `name` with this body, its Clause style numbering in the form `number`, "%1" for the number. */
export function contract(name: string, body: string, number = "Clause %1:"): string {
  const file = wordMadeFile(name, body, {
    numbering: {
      abstracts: `<w:abstractNum w:abstractNumId="${CLAUSES}"><w:multiLevelType w:val="multilevel"/>${level(0, "decimal", number)}${level(1, "lowerLetter", "(%2)")}</w:abstractNum>`,
      nums: `<w:num w:numId="${CLAUSES}"><w:abstractNumId w:val="${CLAUSES}"/></w:num>`,
    },
  });
  withStyles(
    file,
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:numPr><w:numId w:val="${CLAUSES}"/></w:numPr></w:pPr></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="CellText"><w:name w:val="Cell Text"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr></w:style>`,
  );
  return file;
}
