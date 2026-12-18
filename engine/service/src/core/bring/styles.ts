// The styles that brought words and comments name and the file lacks, as the copy that holds them defines them, with
// the styles they are based on or linked to: Word adds "annotation text" and "annotation reference" to a copy it saves
// with a comment, which the reviewer's comment then names. Written through the one style writer (styles/define.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf, type PartText } from "../opc/index.ts";
import { definitionEdits, type Definition } from "../styles/define.ts";
import { attr, children, namedPart, readDocument, related } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

const NAMED = /<w:(?:pStyle|rStyle|tblStyle)\s+w:val=(["'])([^"']+)\1/gu;
const CHAIN = /<w:(?:basedOn|link|next)\s+w:val=(["'])([^"']+)\1/gu;

/** A document's w:style elements as written, by style id. */
function stylesOf(doc: OpenDocument): Map<string, string> {
  const n = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "styles"));
  const out = new Map<string, string>();
  if (n === null) return out;
  for (const c of children(n, n.t.root)) {
    const id = n.name[c] === "w:style" ? attr(n, c, "w", "styleId") : undefined;
    if (id === undefined) continue;
    const r = elementRange(n.t, c);
    out.set(id, n.t.source.slice(r.from, r.to));
  }
  return out;
}

/**
 * The part edits that add, from the first copy that defines it, each style `xml` names that the file lacks; `own`:
 * definitions the bring adds itself (the look of a comment it makes), which no copy's replaces.
 */
export function stylesBrought(
  file: OpenDocument,
  copies: readonly OpenDocument[],
  xml: readonly string[],
  own: readonly Definition[] = [],
): PartText[] {
  const has = readDocument(file).sheet.byId;
  const wanted = [
    ...new Set(xml.flatMap((x) => [...x.matchAll(NAMED)].map((m) => m[2] ?? ""))),
  ].filter((id) => id !== "" && !has.has(id));
  if (wanted.length === 0 && own.length === 0) return [];
  const theirs = copies.map(stylesOf);
  const defs: Definition[] = [...own];
  const seen = new Set<string>(own.flatMap((d) => (d.k === "style" ? [d.id] : [])));
  for (let id = wanted.pop(); id !== undefined; id = wanted.pop()) {
    if (seen.has(id) || has.has(id)) continue;
    seen.add(id);
    const style = theirs.map((s) => s.get(id)).find((s) => s !== undefined);
    if (style === undefined) continue;
    defs.push({ k: "style", id, xml: style });
    for (const m of style.matchAll(CHAIN)) if (m[2] !== undefined) wanted.push(m[2]);
  }
  const made = definitionEdits(file, defs);
  return made.ok ? [...made.edits] : [];
}
