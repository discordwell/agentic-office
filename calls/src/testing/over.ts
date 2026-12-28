// A file with parts written over or new, for what no other helper of the tests writes: links, properties, stray parts.
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";

/** The Word file, workbook or deck with these parts as given, or as they come out of the XML that they had. */
export function over(file: Uint8Array, parts: Readonly<Record<string, string | ((xml: string) => string)>>): Uint8Array {
  const r = openPackage(file, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  const edits = Object.entries(parts).map(([part, given]) => {
    const had = typeof given === "string" ? undefined : partXml(r.doc, part as PartName);
    return { part: part as PartName, text: typeof given === "string" ? given : given(had?.ok === true ? had.xml.text : "") };
  });
  const made = replaceParts(r.doc, edits);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** A <Relationships> with these more in it. */
export const related = (more: string) => (xml: string): string =>
  xml === "" ? `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${more}</Relationships>` : xml.replace("</Relationships>", `${more}</Relationships>`);
