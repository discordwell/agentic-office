// ao check on a file whose sensitivity label a program left out as it saved, in each of the three kinds of file; and on
// a workbook whose print header openpyxl shrank to the size of the sign that a label's header ends in.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** The file with a label as Office keeps one, `removed` where a person took it off. */
function labelled(bytes: Uint8Array, removed = "0"): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet", "presentation", "wordprocessing"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const { doc } = opened;
  const text = (part: PartName): string => {
    const x = partXml(doc, part);
    if (x?.ok !== true) throw new Error(`no ${part}`);
    return x.xml.text;
  };
  const rels = "/_rels/.rels" as PartName;
  const made = replaceParts(doc, [
    { part: "/docMetadata/LabelInfo.xml" as PartName, text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"><clbl:label id="{11111111-2222-3333-4444-555555555555}" enabled="1" method="Privileged" siteId="{66666666-7777-8888-9999-000000000000}" removed="${removed}"/></clbl:labelList>` },
    { part: rels, text: text(rels).replace("</Relationships>", '<Relationship Id="rIdLabel" Type="http://schemas.microsoft.com/office/2020/02/relationships/classificationlabels" Target="docMetadata/LabelInfo.xml"/></Relationships>') },
    { part: CONTENT_TYPES_PART, text: text(CONTENT_TYPES_PART).replace("</Types>", '<Override PartName="/docMetadata/LabelInfo.xml" ContentType="application/vnd.ms-office.classificationlabels+xml"/></Types>') },
  ]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

const bytesOf = (file: string): Uint8Array => new Uint8Array(readFileSync(file));
const book = (): string => {
  const s = new XSheet("Punts");
  s.line(1, 1, [{ v: "Punt" }, { v: "Fee" }]);
  for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + k }]);
  return bookFile("Punts.xlsx", [s]);
};

it.each<[string, () => Uint8Array, string]>([
  ["Punts.xlsx", () => bytesOf(book()), "; openpyxl leaves it out as it saves, so do this after its last save"],
  ["Lettings.docx", () => bytesOf(wordFile("Lettings.docx", "<w:p><w:r><w:t>The barn is let by the week, from Friday noon.</w:t></w:r></w:p>")), "; LibreOffice leaves it out as it saves, so do this after its last save"],
  ["Yard.pptx", () => smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("What waits in the yard"), boxOf("Next", 3, "Sweep the loft", { size: 16 })] }]), ""],
])("names a label gone from %s, and none that stands, or that a person had taken off", async (name, made, by) => {
  const bare = made();
  const file = (bytes: Uint8Array): string => written(name, bytes);
  expect(await findings(file(bare), file(labelled(bare)))).toEqual([
    `- the file: its sensitivity label, which says who may have it, is gone with docMetadata/LabelInfo.xml. Put that part back from the file as it was, with its lines in [Content_Types].xml and _rels/.rels, the one there with Id="rIdLabel", as its old Id may be another's now${by}.`,
  ]);
  expect(await findings(file(labelled(bare)), file(labelled(bare)))).toEqual([]);
  expect(await findings(file(bare), file(labelled(bare, "1")))).toEqual([]);
});

it("names a print header that is too small to read now, and none that was made a little smaller", async () => {
  const headed = (header: string): string =>
    written("Punts.xlsx", editedPart(bytesOf(book()), "xl/worksheets/sheet1.xml", (xml) => xml.replace(/<pageMargins [^>]*>/u, (m) => `${m}<headerFooter><oddHeader>${header.replaceAll("&", "&amp;")}</oddHeader></headerFooter>`)));
  const old = headed('&R&"Aptos"&12&K000000 FOR THE CLUB ONLY&1#');
  expect(await findings(headed('&R&"Aptos"&1 &K000000 FOR THE CLUB ONLY#'), old)).toEqual([
    '- sheet "Punts": the print header "FOR THE CLUB ONLY" now prints at 1 pt, too small to read, where it printed at 12 pt. Write its words and its size as they were (openpyxl: ws.oddHeader.right.text = "FOR THE CLUB ONLY"; ws.oddHeader.right.size = 12).',
  ]);
  expect(await findings(headed('&R&"Aptos"&9&K000000 FOR THE CLUB ONLY'), old)).toEqual([]);
  expect(await findings(old, old)).toEqual([]);
});
