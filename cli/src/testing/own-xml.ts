// A document with a part of customXml, as the programs that keep data of their own in it write one: named by the main
// part, of the type any XML has. Test code only.
import type { PartName } from "@agentic-office/types";
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, mainDocumentPart, openPackage, partXml, relationshipsPartOf, replaceParts, savePackage } from "@agentic-office/service/core/opc";

const LEADS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";

export function withItem(bytes: Uint8Array, xml: string): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const { doc } = opened;
  const edited = (part: PartName, edit: (text: string) => string): { part: PartName; text: string } => {
    const read = partXml(doc, part);
    if (read?.ok !== true) throw new Error(`${part} is no part`);
    return { part, text: edit(read.xml.text) };
  };
  const main = mainDocumentPart(doc);
  if (main === null) throw new Error("no main part");
  const made = replaceParts(doc, [
    { part: "/customXml/item1.xml" as PartName, text: xml },
    edited(relationshipsPartOf(main), (t) => t.replace("</Relationships>", `<Relationship Id="rIdOwn" Type="${LEADS}" Target="../customXml/item1.xml"/></Relationships>`)),
    edited(CONTENT_TYPES_PART as PartName, (t) => (t.includes('Extension="xml"') ? t : t.replace("</Types>", '<Default Extension="xml" ContentType="application/xml"/></Types>'))),
  ]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}
