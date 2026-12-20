// A cell's paragraph takes its table style's spacing over the document's defaults (ECMA-376 17.7.2). A table style
// that sets 0 pt after leaves the paragraphs a session writes into one cell run together, so [cells 8 pt after] in
// the ⟦table⟧ line writes 8 pt on every cell paragraph, though the defaults alone give 8 pt, and ao look then names
// the table no more. A stand-in soffice draws the page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LEAD = "The pond survey for the spring.";
const FIRST = "Plover nests were counted along the north bank in April.";
const SECOND = "The reed beds by the sluice will be cut back before the dredge.";
const STYLE =
  '<w:style w:type="table" w:styleId="PondGrid"><w:name w:val="Pond Grid"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>';
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="PondGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("Task")}${cell("Nesting plan")}</w:tr><w:tr>${cell("What was found?")}${cell("Type here.")}</w:tr></w:tbl>`;

async function saved(file: string, edit: (line: string) => string): Promise<string> {
  editBody(file, (lines) => lines.map(edit));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

/** The look's notes on tables. */
async function notes(file: string): Promise<string[]> {
  const look = await runAo(["look", file], drawing([[LEAD, "Task Nesting plan"]]));
  expect(look.exit, look.text).toBe(0);
  return look.text.split("\n").filter((l) => l.startsWith("table "));
}

/** The space after each paragraph of the answer, as the main part states it. */
const spacing = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p>(?:(?!<\/w:p>).)*?<\/w:p>/gsu)]
    .map((m) => m[0])
    .filter((p) => p.includes("Plover") || p.includes("reed beds"))
    .map((p) => /<w:spacing [^>]*w:after="(\d+)"/u.exec(p)?.[1] ?? "none");

describe("[cells 8 pt after] on a table whose style sets 0 pt after", () => {
  it("writes 8 pt on the cells' paragraphs, where the defaults alone give 8 pt, and look names the table no more", async () => {
    const file = wordFile("Pond survey.docx", `<w:p><w:r><w:t>${LEAD}</w:t></w:r></w:p>${TABLE}`);
    withStyles(file, STYLE);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    await saved(file, (l) => l.replace("| Type here. |", `| ${FIRST} ¶ ${SECOND} |`));
    expect(await notes(file)).toHaveLength(1);
    const said = await saved(file, (l) =>
      l.includes("⟦table") ? l.replace(/^(\{[0-9a-z]{6}\} )/u, "$1[cells 8 pt after] ") : l,
    );
    expect(said).not.toContain("no change was needed");
    expect(spacing(file)).toEqual(["160", "160"]);
    expect(await notes(file)).toEqual([]);
  });
});
