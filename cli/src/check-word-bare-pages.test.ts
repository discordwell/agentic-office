// A Word file whose pages all bore a header and a page number, changed by a script that set section breaks into its text
// as bare markup, or gave even pages ends of their own: ao check names the pages that bear nothing now, while others do.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const said = async (now: string, was: string): Promise<string[]> =>
  (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- ") && l.includes("no longer bear"));

const FIELD = '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>';
const ENDS = [
  { id: "rIdH1", file: "header1.xml", kind: "header" as const, blocks: para("Rules of the orchard, spring edition") },
  { id: "rIdF1", file: "footer1.xml", kind: "footer" as const, blocks: FIELD },
  { id: "rIdF2", file: "footer2.xml", kind: "footer" as const, blocks: para("Hours by the season") },
  { id: "rIdF3", file: "footer3.xml", kind: "footer" as const, blocks: "<w:p/>" },
];
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>';
const refs = (foot = "rIdF1"): string => `<w:headerReference w:type="default" r:id="rIdH1"/><w:footerReference w:type="default" r:id="${foot}"/>`;
const own = (named: string, more = ""): string => `<w:sectPr>${named}${PAGE}${more}</w:sectPr>`;
const broken = (named: string, more = ""): string => `<w:p><w:pPr>${own(named, more)}</w:pPr></w:p>`;

const beds = para("The beds").concat(...Array.from({ length: 8 }, (_, k) => para(`Bed ${k + 1} is weeded by hand in May, and its ditch is kept clear until the last leaves are down in the lane behind it.`)));
const gates = para("The gates").concat(...Array.from({ length: 8 }, (_, k) => para(`Gate ${k + 1} is shut at dusk by whoever leaves last, and its latch is oiled before the frost comes to the lower field.`)));

const rules = (name: string, blocks: string): string => wordFileWithParts(name, blocks, ENDS);
/** The file with even pages of their own switched on. */
function withEven(name: string, file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = "/word/settings.xml" as PartName;
  const read = partXml(opened.doc, part);
  const set = replaceParts(opened.doc, [{ part, text: (read?.ok === true ? read.xml.text : "").replace("</w:settings>", "<w:evenAndOddHeaders/></w:settings>") }]);
  if (!set.ok) throw new Error(set.refusal.detail);
  return written(name, savePackage(set.doc));
}

it("names the pages before a section break that was set in as bare markup", async () => {
  const was = rules("Rules.docx", beds + gates + own(refs()));
  expect(await said(rules("Rules-2.docx", beds + broken("") + gates + own(refs())), was)).toEqual([
    `- the pages of section 1, from "The beds": they no longer bear the header, the footer or the page number, which the pages of section 2 still show. Copy the w:headerReference and w:footerReference of section 2's w:sectPr into section 1's: a section that has none shows those of the one before it, and there is none here.`,
  ]);
  // The first section names them, and the next shows them too.
  expect(await said(rules("Rules-3.docx", beds + broken(refs()) + gates + own("")), was)).toEqual([]);
  // A cover before the text, and a first page with ends of its own.
  expect(await said(rules("Rules-4.docx", para("The orchard and its rules") + broken("") + beds + gates + own(refs())), was)).toEqual([]);
  expect(await said(rules("Rules-5.docx", beds + gates + own(refs(), "<w:titlePg/>")), was)).toEqual([]);
});

it("names the pages whose footer was written anew without the number", async () => {
  const was = rules("Hours.docx", beds + broken(refs()) + gates + own(""));
  const now = rules("Hours-2.docx", beds + broken(refs()) + gates + own('<w:footerReference w:type="default" r:id="rIdF2"/>'));
  expect(await said(now, was)).toEqual([
    `- the pages of section 2, from "The gates": they no longer bear the page number, which the pages of section 1 still show. Put a PAGE field into the footer of section 2 too.`,
  ]);
  // They bore none before.
  expect(await said(now, now)).toEqual([]);
});

it("names every second page where even pages were given ends of their own and none is written", async () => {
  const was = rules("One.docx", beds + gates + own(refs()));
  expect(await said(withEven("Both.docx", was), was)).toEqual([
    "- every second page: it no longer bears the header, the footer or the page number that the others show: the file has even pages of their own switched on, and nothing is written for them. Switch them off (python-docx: doc.settings.odd_and_even_pages_header_footer = False), or write theirs too.",
  ]);
});

it("does not name the pages before a part whose count begins at 1, nor those whose own footer was emptied", async () => {
  const was = rules("Rules.docx", beds + gates + own(refs()));
  expect(await said(rules("Rules-2.docx", beds + broken("") + gates + own(refs(), '<w:pgNumType w:start="1"/>')), was)).toEqual([]);
  expect(await said(rules("Rules-3.docx", beds + broken(refs()) + gates + own('<w:footerReference w:type="default" r:id="rIdF3"/>')), was)).toEqual([]);
});
