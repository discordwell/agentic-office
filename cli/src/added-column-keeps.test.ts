// A column added to a Word table whose cells keep with the next line: the new cells keep with it too, so the rows
// stay on one page and the table's line shows its [cells keep with next] still; beside cells that do not, they do not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const KEEP = "<w:keepNext/>";
const cell = (text: string, pPr: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** Two rows of two cells; the second row's second cell has `last` for its paragraph's properties, the others KEEP. */
const table = (last: string): string =>
  `<w:p><w:r><w:t>The kit</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Peg", KEEP)}${cell("Oak", KEEP)}</w:tr><w:tr>${cell("Dowel", KEEP)}${cell("Ash", last)}</w:tr></w:tbl><w:p/>`;

/** The table with a third column typed at its rows' ends, saved: the paragraphs that keep, and the table's line. */
async function widened(last: string, ...flags: string[]): Promise<{ keeps: number; line: string }> {
  const file = wordFile("Guide.docx", table(last));
  await runAo(["open", file], {});
  editBody(file, (ls) =>
    ls.map((l) => l.replace(/ Oak \|$/u, " Oak | Red |").replace(/ Ash \|$/u, " Ash | Blue |")),
  );
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return {
    keeps: mainXml(file).split(KEEP).length - 1,
    line: bodyLines(file).find((l) => l.includes("⟦table")) ?? "",
  };
}

for (const flags of [[], ["--track"]])
  it(`its cells keep with the next line as their row's do${flags.length > 0 ? ", tracked" : ""}`, async () => {
    const { keeps, line } = await widened(KEEP, ...flags);
    expect(keeps).toBe(6);
    expect(line).toContain("cells keep with next");
  });

it("a cell beside one that does not keep does not", async () => {
  const { keeps } = await widened("");
  expect(keeps).toBe(4);
});
