// A picture typed into a Word file's line as Markdown writes one, ![The quay](quay.jpg): a save puts none in, so it says
// that, and no "!The quay" stands in the document. The other lines of the save are written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell("Berth")}${cell("Depth")}</w:tr></w:tbl>`;

async function opened(blocks = `${para("The berths are dredged each spring.")}${TABLE}${para("The list follows.")}`, header?: string): Promise<string> {
  const file = wordFile("Berths.docx", blocks, header);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}
const save = (file: string, ...flags: string[]): ReturnType<typeof runAo> => runAo(["save", file, ...flags], {});
const SAID = /was not written: a save puts no new picture in a Word file\. Put it in with another program, or take it off the line\./u;

describe("a picture typed as Markdown into a Word file's line", () => {
  it.each([
    "![The quay](quay.jpg)",
    "![](quay.jpg)",
    "![The quay](photos/the quay.png)",
    "![The quay](https://example.com/quay.png)",
    "Seen from the pier: ![The quay](quay.jpg)",
  ])("%s on a line of its own is refused, and the save's other lines are written", async (line) => {
    const file = await opened();
    editBody(file, (lines) => inserted("dredged", "", line)(lines).map((l) => l.replace("The list follows.", "The list is below.")));
    const said = await save(file);
    expect(said.text).toMatch(SAID);
    expect(said.text).toContain("](");
    expect(mainXml(file)).not.toContain("!");
    expect(mainXml(file)).not.toContain("The quay");
    expect(mainXml(file)).toContain("The list is below.");
    expect(bodyLines(file)).toContain(line);
  });

  it("among a standing line's words, in a cell, a new row or a header leaves the words that stood there", async () => {
    const file = await opened(undefined, para("Slipway office"));
    const top = join(`${file}.ao`, "header-footer.md");
    writeFileSync(top, readFileSync(top, "utf8").replace("Slipway office", "Slipway office ![The crest](crest.png)"));
    editBody(file, (lines) =>
      lines.flatMap((l) => {
        const now = l.replace("dredged each", "dredged ![A dredger](dredger.png) each").replace("Depth", "![Depth](depth.png)");
        return /\bBerth\b/u.test(l) ? [now, "| 4 | ![Four](four.png) |"] : [now];
      }),
    );
    const said = await save(file);
    expect(said.text).toMatch(SAID);
    expect((await reopenedLines(file)).join("\n")).toMatch(/dredged each spring[\s\S]*Berth[\s\S]*Depth/u);
    expect(mainXml(file)).not.toMatch(/!|A dredger|Four/u);
  });

  it("leaves words that only end in ! before a link, and a line the file had so", async () => {
    const file = await opened(`${para("Look here: ![The quay](quay.jpg) is how it is typed.")}${para("The list follows.")}`);
    editBody(file, (lines) =>
      lines.map((l) => l.replace("is how it is typed", "is how one types it").replace("The list follows.", "Come![The way there](https://example.com/way)")),
    );
    const said = await save(file);
    expect(said.exit, said.text).toBe(0);
    expect(said.text).not.toMatch(SAID);
    expect(mainXml(file)).toContain("one types it");
    expect(mainXml(file)).toMatch(/Come!<\/w:t>/u);
  });
});
