// The core properties of a file that is made now: who wrote it, where that is said, and when. What they said of the file
// it was made of, who wrote and saved that one, when, how often and when it was printed, goes; its title stays.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { PartPlan } from "../deck-write/parts.ts";
import { childElements, elementRange, escapeText, localName, spliceXml, tagName, type XmlTokens } from "../xml/index.ts";
import { appendToRoot, XML_DECLARATION } from "./edits.ts";
import { packagePart, partXml } from "./package.ts";
import { emptyPropertyPart, NEW_PROPERTY_PART, propertiesPart } from "./properties.ts";

const OF_THE_OLD = new Set(["creator", "lastModifiedBy", "created", "modified", "revision", "lastPrinted", "version"]);
const NAMESPACES = {
  dc: "http://purl.org/dc/elements/1.1/",
  dcterms: "http://purl.org/dc/terms/",
  cp: "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  xsi: "http://www.w3.org/2001/XMLSchema-instance",
} as const;

function written(t: XmlTokens, author: string | null, now: Date): string {
  const day = now.toISOString().replace(/\.\d+Z$/u, "Z");
  // Each declares its own prefix, as the part may bind any to it.
  const el = (prefix: "dc" | "dcterms" | "cp", local: string, text: string): string =>
    prefix === "dcterms"
      ? `<dcterms:${local} xmlns:dcterms="${NAMESPACES.dcterms}" xmlns:xsi="${NAMESPACES.xsi}" xsi:type="dcterms:W3CDTF">${text}</dcterms:${local}>`
      : `<${prefix}:${local} xmlns:${prefix}="${NAMESPACES[prefix]}">${escapeText(text)}</${prefix}:${local}>`;
  // XML has no signs for control characters.
  const name = author?.replace(/\p{Cc}/gu, " ").trim() ?? "";
  const who = name === "" ? [] : [el("dc", "creator", name), el("cp", "lastModifiedBy", name)];
  const gone = childElements(t, t.root).filter((c) => OF_THE_OLD.has(localName(tagName(t, c))));
  return spliceXml(t.source, [
    ...gone.map((c) => ({ ...elementRange(t, c), text: "" })),
    appendToRoot(t, [...who, el("cp", "revision", "1"), el("dcterms", "created", day), el("dcterms", "modified", day)].join("")),
  ]);
}

export function authored(doc: OpenDocument, author: string | null, now: Date): OpenDocument {
  const part = propertiesPart(doc, "core");
  const read = partXml(doc, part);
  const plan = new PartPlan(doc);
  if (read?.ok === true) plan.reshape(part, () => written(read.xml.tokens, author, now));
  else if (packagePart(doc, part) === undefined) addCore(plan, part, author, now);
  const made = plan.build();
  if (!made.ok) throw new Error(`the properties do not read: ${made.refusal.detail}`);
  return made.doc;
}

function addCore(plan: PartPlan, part: PartName, author: string | null, now: Date): void {
  const [form, empty] = [NEW_PROPERTY_PART[part], emptyPropertyPart(part)];
  if (form === undefined || empty === null) return;
  plan.add(part, written(empty, author, now).replace(/^(?!<\?xml)/u, XML_DECLARATION), form.type);
  plan.relate(null, form.rel, { part });
}
