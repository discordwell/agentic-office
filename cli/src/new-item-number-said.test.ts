// The receipt says a new line that is a list's item by the number it prints, (item 3. · Normal), a bulleted
// one as a bullet and a numbered heading with its number: by its style and its space alone it read as a line that was no
// item. A line copied and a cell's paragraph are said so too; a plain line is said as it was.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const num = (id: number, level = 0): string =>
  `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${id}"/></w:numPr>`;
const RULES = [
  "Boats are booked by the hour.",
  "Oars go back in the rack.",
  "Lights are carried after dusk.",
];
/** The starter's list 2 is numbered, its list 1 bulleted. */
const rules = (list: number): string =>
  wordFile(
    "Boat rules.docx",
    [
      para("The boathouse opens at six."),
      ...RULES.map((t) => para(t, `${num(list)}<w:spacing w:after="120"/>`)),
      para("The boathouse closes at nine."),
    ].join(""),
  );

/** The receipt's lines of new lines, once `edit` is saved. */
async function newLines(file: string, edit: (ls: string[]) => string[], ...flags: string[]) {
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  editBody(file, edit);
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  return text.split("\n").flatMap((l) => (l.includes(": new line ") ? [l.replace(/^- /u, "")] : []));
}

describe("a new line that is an item", () => {
  it.each([[], ["--track"]])("is said by the number it prints %s", async (...flags) => {
    const said = await newLines(
      rules(2),
      inserted("Oars go back", "- Life jackets are worn.", "- Dogs stay on the bank."),
      ...flags,
    );
    expect(said).toEqual([
      'body.md line 4: new line "Life jackets are worn." (item 3. · Normal)',
      'body.md line 5: new line "Dogs stay on the bank." (item 4. · Normal)',
    ]);
  });

  it("is said as a bullet in a bulleted list", async () => {
    const said = await newLines(rules(1), inserted("Oars go back", "- Life jackets are worn."));
    expect(said).toEqual([
      'body.md line 4: new line "Life jackets are worn." (bullet · Normal)',
    ]);
  });

  it("is said by its number where it copies an item above", async () => {
    const said = await newLines(rules(2), inserted("Lights are", "- Boats are booked by the hour."));
    expect(said[0]).toContain('new line "Boats are booked by the hour." (item 4. ·');
  });

  it("is no item where it is a plain line", async () => {
    const said = await newLines(rules(2), inserted("opens at six", "It has eight boats."));
    expect(said).toEqual(['body.md line 2: new line "It has eight boats." (Normal)']);
  });

  it("is said by its number in a table's cell", async () => {
    const cell = (xml: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${xml}</w:tc>`;
    const file = wordFile(
      "Boat rota.docx",
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para("Morning"))}${cell(para("Sweep the slip.", num(2)) + para("Air the sails.", num(2)))}</w:tr></w:tbl>${para("The end.")}`,
    );
    const said = await newLines(file, (ls) =>
      ls.map((l) => l.replace("Air the sails.", "Air the sails. ¶ - Oil the locks.")),
    );
    expect(said).toHaveLength(1);
    expect(said[0]).toContain('new line "Oil the locks." (item 3.');
  });
});

describe("a new heading in a numbered outline", () => {
  it("is said with its number", async () => {
    const lvl = (k: number, text: string): string =>
      `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`;
    const heading = (text: string, level: number): string =>
      para(text, `<w:pStyle w:val="Heading${level + 1}"/>${num(7, level)}`);
    const file = wordMadeFile(
      "Quay house manual.docx",
      [heading("Boats", 0), heading("Booking", 1), para("By the hour."), heading("Repairs", 1), para("On Mondays.")].join(""),
      {
        numbering: {
          abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${lvl(0, "%1")}${lvl(1, "%1.%2")}</w:abstractNum>`,
          nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
        },
      },
    );
    const said = await newLines(file, inserted("By the hour", "## Moorings"));
    expect(said).toHaveLength(1);
    expect(said[0]).toMatch(/new line "Moorings" \(numbered 1\.2 · Heading 2/iu);
  });
});
