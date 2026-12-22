// A table whose rows' lines all go, its ⟦table⟧ line alone left in the folder, is deleted with that line, directly and
// tracked. The save called that a fault of its own and left the rows in the file.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { allDecided } from "./testing/all-decided.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
const words = (xml: string): string[] =>
  [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) => m[0].replace(/<[^>]+>/gu, "")).filter((t) => t !== "");

describe.each([[[] as string[]], [["--track"]]])("a table's line left with no rows, saved with %j", (flags) => {
  it("deletes the table and writes the edits beside it", async () => {
    const file = wordFile(
      "Seed store.docx",
      [
        para("The jars are listed by shelf."),
        table(["Jar", "Seed"], ["Shelf one", "Barley"]),
        para("The door is locked at dusk."),
        table(["Lamp", "Oil"], ["Porch", "Full"]),
        para("Signed by the keeper."),
      ].join(""),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.filter((l) => !/\| (Jar|Shelf one) \|/u.test(l)).map((l) => l.replace("at dusk", "at nine")),
    );
    expect(bodyLines(file).filter((l) => l.includes("⟦table"))).toHaveLength(2);
    const { exit, text } = await runAo(["save", file, ...flags], {});
    expect(exit, text).toBe(0);
    const rest = ["The door is locked at nine.", "Lamp", "Oil", "Porch", "Full", "Signed by the keeper."];
    expect(words(allDecided(file, "accept"))).toEqual(["The jars are listed by shelf.", ...rest]);
    expect(allDecided(file, "accept").match(/<w:tbl>/gu)).toHaveLength(1);
    expect(bodyLines(file).filter((l) => l.includes("⟦table")).length).toBe(1);
  });
});
