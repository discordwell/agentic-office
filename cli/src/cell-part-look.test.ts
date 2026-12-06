// A cell paragraph's own indent words, as a save reads them. A new paragraph written with them takes them, and none is
// dropped unsaid. A cell's first paragraph, which shows no anchor, loses its indent when only its words come off.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("<w:p><w:r><w:t>Security</w:t></w:r></w:p>")}${cell('<w:p><w:pPr><w:ind w:left="360"/></w:pPr><w:r><w:t>Audited yearly</w:t></w:r></w:p>')}</w:tr></w:tbl><w:p/>`;

describe("a new paragraph in a cell", () => {
  it("takes the indent its words give, where they differ from the paragraph it copies", async () => {
    const file = wordFile("Terms.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.replace(/Audited yearly \|$/u, "Audited yearly ¶ [indent 54 pt] Tested monthly |"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const tested =
      /<w:p\b(?:(?!<\/w:p>).)*Tested monthly(?:(?!<\/w:p>).)*<\/w:p>/u.exec(mainXml(file))?.[0] ??
      "";
    expect(tested).toMatch(/<w:ind\b[^>]*w:(?:left|start)="1080"/u);
    expect((await reopenedLines(file)).find((l) => l.includes("Tested monthly"))).toContain(
      "[indent 54 pt]",
    );
  });

  it("a cell's first paragraph loses its own indent when its line keeps its words and takes the indent off", async () => {
    const file = wordFile("Terms.docx", TABLE);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) => l.replace("| [indent 18 pt] Audited yearly |", "| Audited yearly |")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("indent taken off");
    const audited =
      /<w:p\b(?:(?!<\/w:p>).)*Audited yearly(?:(?!<\/w:p>).)*<\/w:p>/u.exec(mainXml(file))?.[0] ??
      "";
    expect(audited).not.toMatch(/<w:ind\b[^>]*w:(?:left|start)="360"/u);
  });
});
