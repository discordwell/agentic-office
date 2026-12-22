// The last line of a Word file's body, under a table, written over by new lines: the new lines end the body, and no
// empty paragraph is left after them, directly or once the tracked changes are accepted.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para("Week one")}</w:tc></w:tr></w:tbl>`;

for (const flags of [[], ["--track"]])
  it(`new lines in place of the last one under a table end the body${flags.length === 0 ? "" : ", tracked"}`, async () => {
    const file = wordFile("Tea rota.docx", `${TABLE}${para("Ask in the kitchen.")}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes("Ask in") ? ["Rinse the pot.", "Label the jars."] : [l])),
    );
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const after = mainXml(file).split("</w:tbl>").at(-1) ?? "";
    const paras = after.match(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>|<w:p\/>/gu) ?? [];
    expect(paras.at(-1)).toContain("Label the jars.");
    expect(out.text).not.toContain("was emptied, not deleted");
  });
