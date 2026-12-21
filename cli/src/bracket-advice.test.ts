// A [ ] in a row's cell that names no style of the document is refused with the agent's own row, where only the wrong
// mark is put right, so writing that row saves the edit.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (s: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(s)}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Edition", "Day", "Note")}${row("[0.1]", "[day]", "[First draft]")}</w:tbl>`;

/** The file's placeholder row written as `cells`, saved: the answer, and the row the answer says to write. */
async function filled(cells: string): Promise<{ file: string; text: string; instead: string }> {
  const file = wordFile("Edition log.docx", `${TABLE}${para("[Points.]")}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => l.replace("\\[0.1] | \\[day] | \\[First draft]", cells)),
  );
  const out = await runAo(["save", file], {});
  const instead = /^ {2}write instead: (.*)$/mu.exec(out.text)?.[1] ?? "";
  return { file, text: out.text, instead };
}
const cellsOf = (line: string): string => line.replace(/^\{[^}]*\} /u, "");

describe("a [ ] typed in a cell that names no style", () => {
  it("is answered with the row as typed, its [ written as text", async () => {
    const { file, text, instead } = await filled("0.1 | [day] | First draft");
    expect(text).toContain('the document has no paragraph style "day"');
    expect(cellsOf(instead)).toBe("| 0.1 | \\[day] | First draft |");
    editBody(file, (ls) => ls.map((l) => (l.includes("| [day] |") ? instead : l)));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(bodyLines(file).map(cellsOf)).toContain("| 0.1 | \\[day] | First draft |");
  });

  it("is answered with every cell put right whose own words in [ ] were typed as a tag", async () => {
    const { instead } = await filled("0.1 | [day] | [First draft]");
    expect(cellsOf(instead)).toBe("| 0.1 | \\[day] | \\[First draft] |");
  });

  it("keeps the look words typed beside the name", async () => {
    const { instead } = await filled("0.1 | [day · 6 pt after] 3 May | First draft");
    expect(cellsOf(instead)).toBe("| 0.1 | [6 pt after] 3 May | First draft |");
  });

  it("is answered with the row as typed on a new row", async () => {
    const { instead } = await filled("0.1 | 3 May | First draft |\n| 0.2 | [day] | Second");
    expect(instead).toBe("| 0.2 | \\[day] | Second |");
  });
});
