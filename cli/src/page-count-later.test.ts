// A page count field keeps the count of the file each save writes, not only the save that typed it: a later save
// that adds pages stores the new count (here a stand-in soffice draws two pages, then four). In a tracked folder the
// count goes inside the agent's own pending insertion where the field is one, and is written directly where the field
// is the file's own, as Word writes a count it lays out: no tracked change of it to review.
import { chmodSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SECTION =
  '<w:sectPr><w:headerReference w:type="default" r:id="rIdHead1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const PLAIN = SECTION.replace('<w:headerReference w:type="default" r:id="rIdHead1"/>', "");
const WORDS = [
  "The ferry leaves at seven.",
  "Bicycles ride free.",
  "Tickets cost a little more on board.",
];
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
/** A header that holds Page X of Y, its count stored as 2. */
const OWN_HEADER = `<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>${fld("begin")}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${fld("separate")}<w:r><w:t>1</w:t></w:r>${fld("end")}<w:r><w:t xml:space="preserve"> of </w:t></w:r>${fld("begin")}<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>${fld("separate")}<w:r><w:t>2</w:t></w:r>${fld("end")}</w:p>`;
const ferry = (own: boolean): string =>
  wordFileWithParts(
    "Ferry notes.docx",
    `${WORDS.map(para).join("")}${own ? SECTION : PLAIN}`,
    own ? [{ id: "rIdHead1", file: "header1.xml", kind: "header", blocks: OWN_HEADER }] : [],
  );
const TWO = [[WORDS[0] ?? ""], [WORDS[1] ?? ""]];
const FOUR = [[WORDS[0] ?? ""], [WORDS[1] ?? ""], [WORDS[2] ?? ""], ["The last boat is at six."]];

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
function addLine(file: string, line: string): void {
  expect(existsSync(hfPath(file)), "the folder holds header-footer.md").toBe(true);
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), `${readFileSync(hfPath(file), "utf8")}${line}\n`);
}
function headerXml(file: string): string {
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = /Type="[^"]*\/header" Target="([^"]+)"/u.exec(rels)?.[1] ?? "none";
  return mainXml(file, `/word/${target}`);
}
/** The header's NUMPAGES field's stored result. */
const storedCount = (file: string): string | undefined =>
  /<w:instrText[^>]*> NUMPAGES <\/w:instrText>[\s\S]*?<w:fldChar w:fldCharType="separate"\/><\/w:r>(?:<w:ins [^>]*>)?<w:r>(?:<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t>/u.exec(
    headerXml(file),
  )?.[1];
const addPages = (file: string): void =>
  editBody(file, inserted("Tickets cost a little more", "The last boat is at six."));

describe("a page count field after a later save that moves the pages", () => {
  for (const flags of [[], ["--track"]])
    it(`holds the new count, a field the agent typed (${flags.join("") || "direct"})`, async () => {
      const file = ferry(false);
      await runAo(["open", file, ...flags], {});
      addLine(file, "[section 1 · header] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧");
      expect((await runAo(["save", file], drawing(TWO))).exit).toBe(0);
      expect(storedCount(file)).toBe("2");
      addPages(file);
      const later = await runAo(["save", file], drawing(FOUR));
      expect(later.exit, later.text).toBe(0);
      expect(storedCount(file)).toBe("4");
      expect(later.text).toContain("⟦field NUMPAGES⟧ holds 4");
      expect(readFileSync(hfPath(file), "utf8")).toContain('⟦field NUMPAGES: "4"⟧');
      // Tracked, the count is the agent's own insertion still: no deletion of an old count to review.
      expect(/<w:del /u.test(headerXml(file))).toBe(false);
    });

  for (const flags of [[], ["--track"]])
    it(`holds the new count, a field the file had, written as Word writes it (${flags.join("") || "direct"})`, async () => {
      const file = ferry(true);
      await runAo(["open", file, ...flags], {});
      addPages(file);
      const later = await runAo(["save", file], drawing(FOUR));
      expect(later.exit, later.text).toBe(0);
      expect(storedCount(file)).toBe("4");
      expect(/<w:(ins|del) /u.test(headerXml(file))).toBe(false);
    });
});
