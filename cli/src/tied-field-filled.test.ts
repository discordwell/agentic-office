// A field tied to data in the file (w:dataBinding), as a cover's title is to the file's own: new words in its line's token
// go into the data and into every field tied to the same, so that Word, which goes by the data, shows them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const TITLE = `<w:dataBinding w:prefixMappings="xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'" w:xpath="/ns1:coreProperties[1]/ns0:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/>`;
const tied = (id: number, words: string): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="Title"/><w:id w:val="${id}"/>${TITLE}<w:text/></w:sdtPr><w:sdtContent>${r(words)}</w:sdtContent></w:sdt>`;

it.each([[false], [true]])("writes new words of a tied field into its data and its other places (tracked: %s)", async (track) => {
  const body = `${p(r("On "), tied(1, "Quay rules"), r("."))}${p(r("End of "), tied(2, "Quay rules"))}<w:sectPr/>`;
  const file = wordFileWithParts("Rules.docx", body, [], { title: "Quay rules" });
  await runAo(["open", file, ...(track ? ["--track"] : [])], {});
  editBody(file, (ls) => ls.map((l) => (l.includes("On ") ? l.replace("Quay rules", "Harbour rules") : l)));
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  expect(bodyLines(file).filter((l) => l.includes('⟦control "Harbour rules"⟧'))).toHaveLength(2);
  expect(mainXml(file, "/docProps/core.xml")).toMatch(/<dc:title[^>]*>Harbour rules<\/dc:title>/u);
});
