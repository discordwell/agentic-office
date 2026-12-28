// The XFA packets of a hybrid form: /XFA in the AcroForm dictionary is an array of names and streams, or one stream
// holding the whole XDP. The template and the datasets are each read from the stream that holds them, tokenized by
// core/xml so a fill can splice the datasets packet and keep every other byte.
import type { ObjRef } from "@agentic-office/types";
import { arrayOf, dictOf, refOf, type ObjectDoc } from "../../objects/index.ts";
import { at, catalogOf, resolve } from "../../read/index.ts";
import {
  childElements,
  decodeXmlBytes,
  isElement,
  localName,
  tagName,
  tokenizeXml,
  type XmlTokens,
} from "../../../xml/index.ts";

export interface XfaPacket {
  readonly ref: ObjRef;
  readonly tokens: XmlTokens;
  /** The packet's element in `tokens`. */
  readonly element: number;
}
export type XfaSources =
  | { readonly ok: true; readonly template: XfaPacket; readonly datasets: XfaPacket | null }
  /** ref: the template's stream, else /XFA's first stream, when there is one. */
  | { readonly ok: false; readonly why: string; readonly ref: ObjRef | null };

function parse(doc: ObjectDoc, ref: ObjRef): XmlTokens | string {
  const data = doc.decoded(ref);
  if (!(data instanceof Uint8Array)) return `the packet's filter ${data.filter} is not read`;
  const text = decodeXmlBytes(data);
  if (!text.ok) return text.detail;
  const t = tokenizeXml(text.text);
  return t.ok ? t.tokens : `${t.fault.reason}: ${t.fault.detail}`;
}

/** The first element named `name` at or under `from`, by local name: the least deep, as settings have a <template> too. */
function find(t: XmlTokens, from: number, name: string): number | null {
  let level = isElement(t, from) ? [from] : [];
  for (let depth = 0; depth <= 4; depth++) {
    const hit = level.find((el) => localName(tagName(t, el)) === name);
    if (hit !== undefined) return hit;
    level = level.flatMap((el) => childElements(t, el));
  }
  return null;
}

function packet(doc: ObjectDoc, ref: ObjRef, name: string): XfaPacket | string {
  const t = parse(doc, ref);
  if (typeof t === "string") return t;
  const element = find(t, t.root, name);
  return element === null ? `no <${name}> element` : { ref, tokens: t, element };
}

/** null: the form has no /XFA. */
export function xfaSources(doc: ObjectDoc): XfaSources | null {
  const raw = dictOf(at(doc, catalogOf(doc), "AcroForm"))?.get("XFA");
  const xfa = resolve(doc, raw);
  if (xfa === null) return null;
  const streams = new Map<string, ObjRef>();
  const one = refOf(raw);
  if (xfa.t === "stream" && one !== null) {
    streams.set("template", one);
    streams.set("datasets", one);
  }
  const items = arrayOf(xfa) ?? [];
  for (let i = 0; i + 1 < items.length; i += 2) {
    const name = resolve(doc, items[i]);
    const ref = refOf(items[i + 1]);
    if (name?.t === "str" && ref !== null)
      streams.set(new TextDecoder("latin1").decode(name.v), ref);
  }
  const templateRef = streams.get("template");
  const first = templateRef ?? [...streams.values()][0] ?? null;
  if (templateRef === undefined) return { ok: false, why: "no template packet", ref: first };
  const template = packet(doc, templateRef, "template");
  if (typeof template === "string")
    return { ok: false, why: `the template: ${template}`, ref: first };
  // One stream that holds the whole layer has no data part where it has no such element.
  const whole = one !== null && templateRef === one;
  const datasetsRef = whole && find(template.tokens, template.tokens.root, "datasets") === null ? undefined : streams.get("datasets");
  const datasets = datasetsRef === undefined ? null : packet(doc, datasetsRef, "datasets");
  if (typeof datasets === "string")
    return { ok: false, why: `the datasets: ${datasets}`, ref: first };
  return { ok: true, template, datasets };
}
