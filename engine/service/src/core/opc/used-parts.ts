// The parts of a package that something in it shows or uses. A program that takes a picture, a chart or a header out of
// the text, and leaves the relationship that led to it, keeps the part in the file: nobody is shown it, and anybody who
// gets the file can take it out.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { packagePart, relationshipsOf } from "./package.ts";
import { partKey } from "./part-name.ts";
import type { Relationship } from "./relationships.ts";

/** What a part's XML names by the relationship's id wherever it uses it; every other kind is used by being there. */
export const NAMED: RegExp = /\/(?:image|chart|chartEx|package|oleObject|diagramData|header|footer|video|audio|media)$/u;

/** Whether the relationship's source leads to what it reaches; one of a source that is no XML is taken to. */
function leads(doc: OpenDocument, source: PartName | null, { type, id }: Relationship): boolean {
  if (source === null || !NAMED.test(type)) return true;
  const text = packagePart(doc, source)?.xml?.text;
  return text === undefined || text.includes(`"${id}"`) || text.includes(`'${id}'`);
}

/** The keys (partKey) of the parts that the package leads to from its root. */
export function usedParts(doc: OpenDocument): ReadonlySet<string> {
  const used = new Set<string>();
  const walk = (source: PartName | null): void => {
    for (const r of relationshipsOf(doc, source)) {
      if (r.part === null || used.has(partKey(r.part)) || !leads(doc, source, r)) continue;
      used.add(partKey(r.part));
      walk(r.part);
    }
  };
  walk(null);
  return used;
}
