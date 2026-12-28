// A page header's table reads in header-footer.md as the body's do in theirs: what a cell holds beside its words, a
// floating picture, a text box or a table, puts no line of its own between two rows. Such a line parted the table, and
// a save of any other line took the cells joined down past it apart.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { small } from "./testing/nested.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { partText } from "./testing/word-notes.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (inner = ""): string => `<w:p>${inner}</w:p>`;
const PICTURE =
  '<w:r><w:drawing><wp:anchor behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" simplePos="0" relativeHeight="2"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="457200" cy="457200"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="7" name="Crest"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic></wp:anchor></w:drawing></w:r>';
const cell = (blocks: string, merge = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/>${merge}</w:tcPr>${blocks}</w:tc>`;
const DOWN = '<w:vMerge w:val="restart"/>';
const ON = "<w:vMerge/>";

/** A letter whose head has the club's name in a cell joined down three rows, and in the cell beside it these blocks. */
const letter = (beside: string): string =>
  wordFile(
    "Letter.docx",
    para(run("The meeting is on Monday.")) + para(run("Bring the plans of the shed.")),
    `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${[
      cell(para(run("Heron Rowers")), DOWN) + cell(beside),
      cell(para(), ON) + cell(para(run("The Slip 4"))),
      cell(para(), ON) + cell(para(run("Open on Sundays"))),
    ]
      .map((cells) => `<w:tr>${cells}</w:tr>`)
      .join("")}</w:tbl>${para()}`,
  );
const HEAD = "/word/header1.xml";
const headLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8").split("\n").filter((l) => l !== "");
function editHead(file: string, from: string, to: string): void {
  const path = join(`${file}.ao`, "header-footer.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(from, to));
}
const bare = (l: string): string => l.replaceAll(/\{[0-9a-z]{6}\} ?/gu, "");

async function saved(file: string): Promise<string> {
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

const HELD = {
  "a floating picture": para(run("By post: ") + PICTURE),
  "a text box": para(boxRun(para(run("Founded in 1921")))) + para(run("By post:")),
  "a table": small([["Tel.", "0412"]]) + para(run("By post:")),
};

describe("a page header's table", () => {
  for (const [name, beside] of Object.entries(HELD))
    for (const mode of [[], ["--track"]])
      it(`keeps its cells joined down past ${name} as a word of the body changes${mode.length > 0 ? ", tracked" : ""}`, async () => {
        const file = letter(beside);
        const was = partText(file, HEAD);
        expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
        editBody(file, (lines) => lines.map((l) => l.replace("Monday", "Tuesday")));
        const said = await saved(file);
        expect(partText(file, HEAD)).toBe(was);
        expect(said).toMatch(/^Proven unchanged: every other block, headers and footers,/mu);
      });

  it("shows what a cell holds in its row, and a table there right under the row, indented", async () => {
    const file = letter(HELD["a floating picture"]);
    await runAo(["open", file], {});
    expect(headLines(file).map(bare).slice(1)).toEqual([
      '| Heron Rowers | By post:  ¶ ⟦floating picture "Crest" · alt text absent⟧ |',
      "| ⟨merged above⟩ | The Slip 4 |",
      "| ⟨merged above⟩ | Open on Sundays |",
      "[section 1 · header] ",
    ]);
    const other = letter(HELD["a table"]);
    await runAo(["open", other], {});
    expect(headLines(other).map(bare)[1]).toContain("| ⟦table⟧ ¶ By post: |");
    expect(headLines(other).map(bare).slice(2, 4)).toEqual([
      expect.stringMatching(/^ {4}.*⟦table · 1 row × 2 columns/u) as string,
      "    | Tel. | 0412 |",
    ]);
  });

  it("takes new words in the table a cell holds, and in a text box there", async () => {
    const file = letter(HELD["a table"]);
    await runAo(["open", file], {});
    editHead(file, "0412", "0415");
    await saved(file);
    expect(partText(file, HEAD)).toContain(">0415<");
    const boxed = letter(HELD["a text box"]);
    await runAo(["open", boxed], {});
    editHead(boxed, "Founded in 1921", "Founded in 1912");
    await saved(boxed);
    expect(partText(boxed, HEAD)).toContain("Founded in 1912");
    for (const f of [file, boxed]) expect(partText(f, HEAD).match(/<w:vMerge(?: w:val="restart")?\/>/gu)).toEqual([DOWN, ON, ON]);
  });
});
