// ao check on a new section of a Word file that has the page start and the first page of the one it was copied from.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const FIELD = '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>';
const ENDS = [
  { id: "rIdH1", file: "header1.xml", kind: "header" as const, blocks: para("Rules of the orchard, the cover") },
  { id: "rIdF1", file: "footer1.xml", kind: "footer" as const, blocks: FIELD },
];
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>';
const REFS = '<w:headerReference w:type="first" r:id="rIdH1"/><w:footerReference w:type="default" r:id="rIdF1"/>';
const [START, FIRST] = ['<w:pgNumType w:start="1"/>', "<w:titlePg/>"];
const own = (named: string, more = "", type = ""): string => `<w:sectPr>${named}${type}${PAGE}${more}</w:sectPr>`;
const broken = (named: string, more = "", type = ""): string => `<w:p><w:pPr>${own(named, more, type)}</w:pPr></w:p>`;
const beds = para("The beds are weeded by hand in May.");
const annex = para("Annex: what the trees gave") + para("Forty crates of early apples.");
const rules = (blocks: string): string => wordFileWithParts("Rules.docx", blocks, ENDS);

async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /count from|opens shows/u.test(l));
}

it("names pages that count from 1 again, and the cover's header on the new section's first page", async () => {
  const was = rules(beds + own(REFS, START + FIRST));
  expect(await said(rules(beds + broken(REFS, START + FIRST) + annex + own("", START + FIRST)), was)).toEqual([
    `- the text: the pages count from 1 again from "Annex: what the trees gave" on: the new section has the page start of the one it was copied from. Take w:start off the new section's w:pgNumType, unless its pages are to count anew.`,
    `- the text: the page that "Annex: what the trees gave" opens shows the header or footer of the file's first page, "Rules of the orchard, the cover": the new section was copied from the first one. Take w:titlePg out of the new section (python-docx: section.different_first_page_header_footer = False), unless it is to open with a page of its own kind.`,
  ]);
});

it("says nothing where the new section counts on, starts within a page, or the file's parts each began anew", async () => {
  const was = rules(beds + own(REFS, START + FIRST));
  expect(await said(rules(beds + broken(REFS, START + FIRST) + annex + own("")), was)).toEqual([]);
  const flows = '<w:type w:val="continuous"/>';
  expect(await said(rules(beds + broken(REFS, START + FIRST) + annex + own("", START + FIRST, flows)), was)).toEqual([]);
  const parts = beds + broken(REFS, START + FIRST) + para("The gates are shut at dusk.") + broken("", START + FIRST);
  expect(await said(rules(parts + annex + own("", START + FIRST)), rules(parts + para("The end.") + own("")))).toEqual([]);
});

it("names the first page that lost its own header, or its blank one, when the sections were set anew", async () => {
  const both = '<w:headerReference w:type="first" r:id="rIdH1"/><w:footerReference w:type="default" r:id="rIdF1"/>';
  const lines = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- page 1"));
  const was = rules(beds + own(both, FIRST));
  expect(await lines(rules(beds + broken(both) + annex + own(both)), was)).toEqual([
    `- page 1: it shows the header or footer of the other pages now, "Page", where it had its own, "Rules of the orchard, the cover": the first section lost its w:titlePg. Set it again (python-docx: section.different_first_page_header_footer = True), with the first page's own header or footer, unless page 1 is to look like the others.`,
  ]);
  const bare = '<w:footerReference w:type="default" r:id="rIdF1"/>';
  expect(await lines(rules(beds + broken(bare) + annex + own(bare)), rules(beds + own(bare, FIRST)))).toEqual([expect.stringContaining('now, "Page", where it had none')]);
  expect(await lines(rules(beds + broken(both, FIRST) + annex + own(both)), was)).toEqual([]);
  expect(await lines(rules(annex + broken(bare) + beds + own(bare)), rules(beds + own(bare, FIRST)))).toEqual([]);
});
