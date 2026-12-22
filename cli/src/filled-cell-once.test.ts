// The receipt of a save that fills a form's empty cells says each cell once: the words typed into it with the font and
// size they took from the cells around it on the one line, where the look stood on a second. A look given to words a
// cell held before stays a line of its own.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SET = '<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="18"/></w:rPr>';
const cell = (words: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${words === "" ? "" : `<w:r>${SET}<w:t>${words}</w:t></w:r>`}</w:p></w:tc>`;
const ROWS = [
  ["Hive", "Queen", "Frames"],
  ["North wall", "", ""],
  ["Orchard", "", "eleven"],
  ["Checked by", "", ""],
];
const FORM = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${"<w:gridCol w:w=\"3000\"/>".repeat(3)}</w:tblGrid>${ROWS.map(
  (r) => `<w:tr>${r.map(cell).join("")}</w:tr>`,
).join("")}</w:tbl><w:p/>`;

/** The save's answer's first line and its change lines, after each [row's words, the row now] edit. */
async function filled(edits: readonly (readonly [string, string])[], ...flags: string[]): Promise<string[]> {
  const file = wordFile("Hive form.docx", FORM);
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => {
      const now = edits.find(([row]) => l.includes(`| ${row} |`))?.[1];
      return now === undefined ? l : `${l.slice(0, l.indexOf("|"))}${now}`;
    }),
  );
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text.split("\n").filter((l) => /^(?:Saved|- body\.md line)/u.test(l));
}
const LOOK = "made Georgia, 9 pt, as the cells around it";

it("says each filled cell once, its words with the look they took, and counts it once", async () => {
  const edits = [
    ["North wall", "| North wall | marked blue | nine |"],
    ["Orchard", "| Orchard | unmarked | eleven |"],
  ] as const;
  for (const flags of [[], ["--track"]]) {
    const [head, ...lines] = await filled(edits, ...flags);
    expect(head).toMatch(/^Saved Hive form\.docx: 3 changes, /u);
    expect(lines).toEqual([
      `- body.md line 3: added "marked blue" ${LOOK}`,
      `- body.md line 3: added "nine" ${LOOK}`,
      `- body.md line 4: added "unmarked" ${LOOK}`,
    ]);
  }
});

it("keeps a line of its own for the look given to words a cell held", async () => {
  const lines = await filled([["Orchard", "| Orchard | unmarked | **eleven** |"]]);
  expect(lines).toEqual([
    expect.stringMatching(/: 2 changes, /u),
    `- body.md line 4: added "unmarked" ${LOOK}`,
    '- body.md line 4: "eleven" made bold',
  ]);
});
