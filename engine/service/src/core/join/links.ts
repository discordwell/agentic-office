// What leads out of a part to another or to the file's data, as it stands in the joined file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { customXmlParts, namedPart, type Named } from "../wml/index.ts";
import { attr } from "../wml/names.ts";
import { attributesOf, escapeAttribute, localName, type XmlSplice } from "../xml/index.ts";
import { FILE_STORES, idsAt } from "./ids.ts";
import { goneAt } from "./theme.ts";

/** The splices that give the relationships a part names the ids they have; `to` null: the part keeps its own. */
export function relationSplices(n: Named, to: ((id: string) => string) | null, reaching: (id: string) => string): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i] ?? "";
    // A diagram's data names its drawing by the id the part that shows the diagram has for it (MS-ODRAWXML 2.2.1).
    const diagram = name.endsWith("}:dataModelExt");
    if (name === "" || (to === null && !diagram)) continue;
    for (const a of attributesOf(n.t, i)) {
      const colon = a.name.indexOf(":");
      const own = colon >= 0 && n.scope[i]?.get(a.name.slice(0, colon)) === "r";
      const now = diagram && localName(a.name) === "relId" ? reaching(a.raw) : own && to !== null ? to(a.raw) : a.raw;
      if (now !== a.raw) out.push({ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(now) });
    }
  }
  return out;
}

/** A control bound to the title or another property of its file keeps its words: the joined file has properties of its own. */
export function unboundSplices(n: Named): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === "w:dataBinding" && FILE_STORES.has((attr(n, i, "w", "storeItemID") ?? "").toUpperCase())) out.push(goneAt(n, i));
  return out;
}

/** The file's data parts that its controls are bound to. */
export function boundData(doc: OpenDocument, parts: readonly Named[]): PartName[] {
  const asked = new Set<string>();
  for (const n of parts)
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === "w:dataBinding") for (const x of idsAt(n, i)) asked.add(x.value.toUpperCase());
  if (asked.size === 0) return [];
  return customXmlParts(doc).flatMap(({ part }) => {
    const props = relationshipsOf(doc, part).flatMap((r) => namedPart(doc, r.part) ?? []);
    const ids = props.flatMap((n) => idsAt(n, n.t.root).map((x) => x.value.toUpperCase()));
    return ids.some((id) => asked.has(id)) ? [part] : [];
  });
}
