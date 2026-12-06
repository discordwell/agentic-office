// A PropertiesPlan written: each property's element given its new text, or added last in its part's root. Direct in
// either mode, as Word tracks no property. A part is written once per batch, with the property a bound control's
// fill writes (write-fill.ts): of two writes of one element, the later wins. A part the file lacks is made as Word
// writes it, with the package's relationship to it and its content type.
import type { PartName } from "@agentic-office/types";
import {
  NEW_PROPERTY_PART,
  partXml,
  propertySplice,
  PROPERTY_AT,
  XML_DECLARATION,
} from "../opc/index.ts";
import { spliceXml, tokenizeXml, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import type { ConstructState } from "./host.ts";
import type { PropertiesPlan } from "./properties.ts";

/** The part's tokens, or a new part's as Word writes it empty; null for a part that does not read. */
function tokensOf(s: ConstructState, part: PartName): XmlTokens | null {
  const read = partXml(s.host.state.doc, part);
  if (read !== undefined) return read.ok ? read.xml.tokens : null;
  const made = NEW_PROPERTY_PART[part];
  const fresh = made === undefined ? null : tokenizeXml(`${XML_DECLARATION}${made.text}`);
  return fresh?.ok === true ? fresh.tokens : null;
}

export function writeProperties(s: ConstructState, plan: PropertiesPlan): void {
  for (const p of plan.set) {
    const part = PROPERTY_AT[p.name].part;
    const tokens = tokensOf(s, part);
    if (tokens === null) continue;
    s.propertyEdit(part, propertySplice(tokens, p.name, p.after));
    s.declare({
      op: plan.op,
      kind: "property",
      on: null,
      key: p.name,
      before: p.before,
      after: p.after,
    });
  }
}

/** Each property part the batch edits, written once; a new one registered with the package. */
export function finishProperties(s: ConstructState): void {
  for (const [part, splices] of s.properties) {
    const tokens = tokensOf(s, part);
    if (tokens === null) continue;
    const merged: XmlSplice[] = [];
    for (const x of splices) {
      const k = merged.findIndex((m) => m.from === x.from && m.to === x.to && m.from < m.to);
      if (k < 0) merged.push(x);
      else merged[k] = x;
    }
    s.fresh.push({ part, text: spliceXml(tokens.source, merged) });
    const made = NEW_PROPERTY_PART[part];
    if (made !== undefined && partXml(s.host.state.doc, part) === undefined)
      s.registry.push({ source: null, fresh: [{ name: part, rel: made.rel, type: made.type }] });
  }
}
