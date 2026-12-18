// A page count field a save types keeps, as its stored result, the count of the saved file's pages as ao look's
// converter lays it out (here a stand-in soffice that draws three pages), so a viewer that does not count the pages
// again shows the number ao look shows; with no converter it keeps a sound count, 1. ao undo takes the whole save back.
import { chmodSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const WORDS = [
  "Climbers bring their own ropes and helmets to every meet.",
  "The bunk room sleeps twelve and the stove is lit at five.",
  "Each climb is graded in the club book by the door.",
];
const club = (): string =>
  wordFileWithParts("Club notes.docx", `${WORDS.map(para).join("")}${SECTION}`, []);
const THREE = [[WORDS[0] ?? ""], [WORDS[1] ?? ""], [WORDS[2] ?? ""]];

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
function addLine(file: string, line: string): void {
  expect(existsSync(hfPath(file)), "the folder holds header-footer.md").toBe(true);
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), `${readFileSync(hfPath(file), "utf8")}${line}\n`);
}
/** The file's header part. */
function headerXml(file: string): string {
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = /Type="[^"]*\/header" Target="([^"]+)"/u.exec(rels)?.[1] ?? "none";
  return mainXml(file, `/word/${target}`);
}
/** The header part's NUMPAGES field's stored result. */
const storedCount = (file: string): string | undefined =>
  /<w:instrText[^>]*> NUMPAGES <\/w:instrText>[\s\S]*?<w:fldChar w:fldCharType="separate"\/><\/w:r><w:r>(?:<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t>/u.exec(
    headerXml(file),
  )?.[1];

describe("a page count field a save types", () => {
  it.each([[[]], [["--track"]]] as const)(
    "holds the count of the saved file's pages as LibreOffice lays it out (%j)",
    async (flags) => {
      const file = club();
      const before = readFileSync(file);
      await runAo(["open", file, ...flags], {});
      addLine(file, "[section 1 · header] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧");
      const saved = await runAo(["save", file], drawing(THREE));
      expect(saved.exit, saved.text).toBe(0);
      expect(storedCount(file)).toBe("3");
      expect(saved.text).toContain("⟦field NUMPAGES⟧ holds 3");
      expect(readFileSync(hfPath(file), "utf8")).toContain('⟦field NUMPAGES: "3"⟧');
      // Tracked, the field is the save's own insertion still: no deletion of its first count is left to review.
      expect(/<w:del /u.test(headerXml(file))).toBe(false);
      expect((await runAo(["undo", file], {})).exit).toBe(0);
      expect(readFileSync(file).equals(before)).toBe(true);
    },
  );

  it("keeps a count of 1 where no converter lays the file out", async () => {
    const file = club();
    await runAo(["open", file], {});
    addLine(file, "[section 1 · header] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(storedCount(file)).toBe("1");
    expect(saved.text).not.toContain("⟦field NUMPAGES⟧ holds");
  });
});
