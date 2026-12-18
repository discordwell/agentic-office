// A table's whole width and fixed columns on its line: [width N%] or [width N pt] and [fixed columns] show where the file
// has them, set them where written, and taking them off makes the table as wide as its columns, the columns fitting
// their words. Tracked, the change is a table property change Reject takes back.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const td = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const table = (tblPr: string): string =>
  `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${td("Oak")}${td("Ash")}</w:tr><w:tr>${td("Elm")}${td("Yew")}</w:tr></w:tbl>`;
const FILE = (tblPr: string): string =>
  wordFile("Hedge list.docx", `<w:p><w:r><w:t>Hedge list.</w:t></w:r></w:p>${table(tblPr)}<w:p/>`);

/** The table's own properties, less a tracked change's record of the old ones. */
const tblPr = (file: string): string =>
  (/<w:tblPr>([\s\S]*?)<\/w:tblPr>/u.exec(mainXml(file))?.[1] ?? "").replace(
    /<w:tblPrChange\b[\s\S]*$/u,
    "",
  );
const tableLine = (ls: readonly string[]): string => ls.find((l) => l.includes("⟦table ·")) ?? "";

describe("a table's whole width and fixed columns", () => {
  it("show on its line where the file has them", async () => {
    const file = FILE('<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/>');
    await runAo(["open", file], {});
    expect(tableLine(bodyLines(file))).toMatch(
      /\[width 100% · fixed columns · widths 150 pt, 150 pt\]/u,
    );
  });

  for (const track of [false, true])
    it(`are set from its line${track ? ", tracked" : ""}`, async () => {
      const file = FILE('<w:tblW w:w="6000" w:type="dxa"/>');
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (ls) =>
        ls.map((l) =>
          l.includes("⟦table ·") ? l.replace("[widths", "[width 100% · fixed columns · widths") : l,
        ),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      expect(tblPr(file)).toContain('<w:tblW w:w="5000" w:type="pct"/>');
      expect(tblPr(file)).toContain('<w:tblLayout w:type="fixed"/>');
      if (track) expect(mainXml(file)).toContain("<w:tblPrChange ");
      expect(tableLine(await reopenedLines(file))).toMatch(/width 100% · fixed columns/u);
    });

  it("taken off, leave the table as wide as its columns, which fit their words", async () => {
    const file = FILE('<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/>');
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) => (l.includes("⟦table ·") ? l.replace("width 100% · fixed columns · ", "") : l)),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(tblPr(file)).toContain('<w:tblW w:w="0" w:type="auto"/>');
    expect(tblPr(file)).not.toContain("<w:tblLayout");
  });
});
