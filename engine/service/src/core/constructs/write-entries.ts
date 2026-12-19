// Entry plans written, by namespace: the part that holds it edited, or a new data part with its properties part, its
// ds:itemID hashed from the proposal and the op so a replay writes the same bytes (as comments/ids.ts hashes ids).
import { HexIds } from "../comments/ids.ts";
import {
  CONTENT_TYPES_PART,
  freeName,
  mainDocumentPart,
  packagePart,
  XML_DECLARATION,
} from "../opc/index.ts";
import {
  CUSTOM_XML_PROPS_REL,
  CUSTOM_XML_PROPS_TYPE,
  CUSTOM_XML_REL,
  DATASTORE_NS,
} from "../wml/index.ts";
import {
  elementRange,
  escapeAttribute,
  escapeText,
  spliceXml,
  tagName,
  type XmlSplice,
} from "../xml/index.ts";
import { appendToRoot } from "../opc/index.ts";
import type { EntryPlan } from "./entry.ts";
import type { ConstructState } from "./host.ts";

const q = (v: string): string => `"${escapeAttribute(v, '"')}"`;

function entryXml(prefix: string, key: string, value: string): string {
  const el = prefix === "" ? "entry" : `${prefix}:entry`;
  return `<${el} key=${q(key)}>${escapeText(value)}</${el}>`;
}

/** A GUID hashed from `seed`, so the same seed names the same data store item. */
export function guid(seed: string): string {
  const h = new HexIds(new Set(), 0xffffffff);
  const [a, b, c, d] = [0, 1, 2, 3].map((k) => h.next(`${seed}:${k}`));
  const x = `${a}${b}${c}${d}`;
  return `{${x.slice(0, 8)}-${x.slice(8, 12)}-${x.slice(12, 16)}-${x.slice(16, 20)}-${x.slice(20, 32)}}`;
}

/** True when the content types give .xml a default, so a data part needs no override. */
function xmlDefault(s: ConstructState): boolean {
  const text = packagePart(s.host.state.doc, CONTENT_TYPES_PART)?.xml?.text ?? "";
  return /<(?:\w+:)?Default\b[^>]*\bExtension\s*=\s*["']xml["']/iu.test(text);
}

function editPart(s: ConstructState, plans: readonly EntryPlan[]): void {
  const part = plans[0]?.part;
  if (part === null || part === undefined) return;
  const t = part.tokens;
  const name = tagName(t, t.root);
  const prefix = name.includes(":") ? (name.split(":")[0] ?? "") : "";
  const splices: XmlSplice[] = [];
  const added: string[] = [];
  for (const p of plans) {
    if (p.entry !== null) {
      const range = elementRange(t, p.entry.at);
      splices.push({ ...range, text: p.value === null ? "" : entryXml(prefix, p.key, p.value) });
    } else if (p.value !== null) added.push(entryXml(prefix, p.key, p.value));
  }
  if (added.length > 0) splices.push(appendToRoot(t, added.join("")));
  s.fresh.push({ part: part.part, text: spliceXml(t.source, splices) });
}

function newPart(s: ConstructState, plans: readonly EntryPlan[]): void {
  const first = plans[0];
  if (first === undefined) return;
  const doc = s.host.state.doc;
  const item = freeName(doc, "/customXml/", "item", true, s.made);
  s.made.add(item.toLowerCase());
  const props = freeName(doc, "/customXml/", "itemProps", true, s.made);
  s.made.add(props.toLowerCase());
  const entries = plans
    .flatMap((p) => (p.value === null ? [] : [entryXml("", p.key, p.value)]))
    .join("");
  s.fresh.push({
    part: item,
    text: `${XML_DECLARATION}<entries xmlns=${q(first.namespace)}>${entries}</entries>`,
  });
  const id = guid(`${s.host.ctx.proposal}:${first.op}:${first.namespace}`);
  s.fresh.push({
    part: props,
    text: `${XML_DECLARATION}<ds:datastoreItem ds:itemID="${id}" xmlns:ds="${DATASTORE_NS}"><ds:schemaRefs/></ds:datastoreItem>`,
  });
  const main = mainDocumentPart(doc);
  s.registry.push(
    {
      source: main,
      fresh: [{ name: item, rel: CUSTOM_XML_REL, type: xmlDefault(s) ? null : "application/xml" }],
    },
    {
      source: item,
      fresh: [{ name: props, rel: CUSTOM_XML_PROPS_REL, type: CUSTOM_XML_PROPS_TYPE }],
    },
  );
}

/** Every entry plan of the batch written, each namespace's part once. */
export function writeEntries(s: ConstructState, plans: readonly EntryPlan[]): void {
  const byNs = new Map<string, EntryPlan[]>();
  for (const p of plans) byNs.set(p.namespace, [...(byNs.get(p.namespace) ?? []), p]);
  for (const group of byNs.values()) {
    if (group[0]?.part === null) newPart(s, group);
    else editPart(s, group);
    for (const p of group)
      s.declare({
        op: p.op,
        kind: "entry",
        on: null,
        key: `${p.namespace} ${p.key}`,
        before: p.entry?.value ?? null,
        after: p.value,
      });
  }
}
