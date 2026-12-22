// A table whose every row has an exact height is a sheet of labels: a page may break between any two of its rows, as the
// labels are cut apart. ao look gives no advice to keep its rows together, which would leave a label's room empty, nor
// to repeat its first row; a table of rows at least that high keeps the advice.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing, para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const JARS = ["Quince jelly", "Damson cheese", "Medlar butter"];
const BORDERS = ["top", "left", "bottom", "right", "insideH", "insideV"]
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`)
  .join("");
/** A table of one column, a row 143.5 mm high a jar, its words bold; `rule`: how the height is set. */
const sheet = (rule: "exact" | "atLeast"): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${BORDERS}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${JARS.map(
    (jar) =>
      `<w:tr><w:trPr><w:trHeight w:val="8136" w:hRule="${rule}"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p>${run(jar).replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>")}</w:p></w:tc></w:tr>`,
  ).join("")}</w:tbl>${para("")}`;

/** What ao look says of the table where its pages draw these rows. */
async function said(rule: "exact" | "atLeast", pages: string[][]): Promise<string[]> {
  const file = wordFile("Labels.docx", sheet(rule));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const looked = await runAo(["look", file], drawing(pages));
  expect(looked.exit).toBe(0);
  return looked.text.split("\n").filter((l) => /^page \d+: /u.test(l) && l.includes("table"));
}
const [first = "", second = "", third = ""] = JARS;

describe("a sheet of labels in ao look", () => {
  it("gets no advice to keep its last two rows together", async () => {
    expect(await said("exact", [[first, second], [third]])).toEqual([]);
    const high = await said("atLeast", [[first, second], [third]]);
    expect(high.filter((l) => l.includes("[last rows kept] on its ⟦table⟧ line"))).toHaveLength(1);
  });

  it("gets none to repeat its first row where one label fills a page", async () => {
    expect(await said("exact", [[first], [second], [third]])).toEqual([]);
  });
});
