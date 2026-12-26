// ao check on words in a content control that Word takes from the file's own title, or from data in the file, as it opens
// it: a script that writes the words alone leaves the old ones to a reader.
import { afterEach, expect, it } from "vitest";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NAMES = "xmlns:ns0='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' xmlns:ns1='http://purl.org/dc/elements/1.1/'";
const TITLE = "/ns0:coreProperties[1]/ns1:title[1]";
const control = (words: string, kind = "<w:text/>", path = TITLE): string =>
  `<w:p><w:sdt><w:sdtPr><w:alias w:val="Title"/><w:id w:val="5"/><w:dataBinding w:prefixMappings="${NAMES}" w:xpath="${path}" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/>${kind}</w:sdtPr><w:sdtContent><w:r><w:t>${words}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
const file = (title: string, body: string): string => wordFile("Tides.docx", `${body}${para("The boats go out at six.")}`, undefined, title);

async function findings(now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("content control"));
}

it("names the words that a reader does not see, with and without the file as it was", async () => {
  const old = file("Tides in spring", control("Tides in spring"));
  const line = (rest: string): string => `- the text: "Tides in autumn" stands in a content control that Word fills from the file's title as it opens the file, and a reader sees "Tides in spring"${rest} (python-docx: doc.core_properties.title).`;
  expect(await findings(file("Tides in spring", control("Tides in autumn")), old)).toEqual([line(" again. Write it there too")]);
  expect(await findings(file("Tides in spring", control("Tides in autumn")))).toEqual([line(". Make the two agree")]);
});

it("says nothing where the two agree, the title alone was changed, or nothing fills the words", async () => {
  const old = file("Tides in spring", control("Tides in spring"));
  expect(await findings(file("Tides in autumn", control("Tides in  autumn")), old)).toEqual([]);
  expect(await findings(file("Tides in autumn", control("Tides in spring")), old)).toEqual([]);
  expect(await findings(file("Tides in spring", control("[Title]", "<w:showingPlcHdr/><w:text/>")))).toEqual([]);
  expect(await findings(file("Tides in spring", control("Tides in autumn", "<w:richText/>")))).toEqual([]);
  expect(await findings(file("Tides in spring", control("Tides in autumn", "<w:text/>", "/ns0:coreProperties[1]/ns1:subject[1]")))).toEqual([]);
});

it("holds every model's turn", () => {
  expect(isSure({ key: `bound behind ${TITLE}`, rank: 1 })).toBe(true);
});
