// A redline's revisions turned the other way: each insertion and deletion under one stamp, of runs or of a paragraph
// mark, becomes the other, its text elements renamed to match, under a new stamp. A redline written on a later
// version toward an earlier one reads, once turned, as the change from the earlier to the later.
import type { OpenDocument } from "@agentic-office/contracts";
import type { TurnStamp } from "@agentic-office/types";
import { packageParts, replaceParts } from "../opc/index.ts";
import { attr, nameElements, type Named } from "../wml/index.ts";
import {
  attributesOf,
  escapeAttribute,
  localName,
  prefixOf,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
} from "../xml/index.ts";

const OTHER: Readonly<Record<string, string>> = { "w:ins": "del", "w:del": "ins" };
const TEXT: Readonly<Record<string, Readonly<Record<string, string>>>> = {
  "w:ins": { "w:t": "delText", "w:instrText": "delInstrText" },
  "w:del": { "w:delText": "t", "w:delInstrText": "instrText" },
};

/** Element `el` renamed to `local` under its own prefix, start and end tag. */
function renamed(n: Named, el: number, local: string): XmlSplice[] {
  const t = n.t;
  const prefix = prefixOf(tagName(t, el));
  const name = prefix === "" ? local : `${prefix}:${local}`;
  const out: XmlSplice[] = [{ from: (t.start[el] ?? 0) + 1, to: t.nameEnd[el] ?? 0, text: name }];
  if (t.kind[el] === TOKEN.start) {
    const end = t.pair[el] ?? el;
    out.push({ from: (t.start[end] ?? 0) + 2, to: t.nameEnd[end] ?? 0, text: name });
  }
  return out;
}

/** The values of element `el`'s author and date set to the stamp's. */
function restamped(n: Named, el: number, to: TurnStamp): XmlSplice[] {
  return attributesOf(n.t, el).flatMap((a) => {
    const local = localName(a.name);
    const value = local === "author" ? to.author : local === "date" ? to.date : null;
    return value === null || prefixOf(a.name) === ""
      ? []
      : [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, '"') }];
  });
}

/** The nearest w:ins or w:del that holds token `i`, or -1. */
function revisionAround(n: Named, i: number): number {
  let a = n.t.parent[i] ?? -1;
  while (a !== -1 && OTHER[n.name[a] ?? ""] === undefined) a = n.t.parent[a] ?? -1;
  return a;
}

function partSplices(n: Named, from: TurnStamp, to: TurnStamp): XmlSplice[] {
  const t = n.t;
  const out: XmlSplice[] = [];
  for (let i = 0; i < t.count; i++) {
    const name = n.name[i] ?? "";
    const other = OTHER[name];
    if (other === undefined || (t.kind[i] !== TOKEN.start && t.kind[i] !== TOKEN.empty)) continue;
    if (attr(n, i, "w", "author") !== from.author || attr(n, i, "w", "date") !== from.date)
      continue;
    out.push(...renamed(n, i, other), ...restamped(n, i, to));
    if (t.kind[i] !== TOKEN.start) continue;
    const texts = TEXT[name] ?? {};
    for (let j = i + 1; j < (t.pair[i] ?? i); j++) {
      const local = texts[n.name[j] ?? ""];
      if (local === undefined || t.kind[j] === TOKEN.end || revisionAround(n, j) !== i) continue;
      out.push(...renamed(n, j, local));
    }
  }
  return out;
}

/** `doc` with every run and mark insertion or deletion under `from` turned and stamped `to`. */
export function turnRevisions(doc: OpenDocument, from: TurnStamp, to: TurnStamp): OpenDocument {
  const edits = packageParts(doc).flatMap((part) => {
    const xml = part.xml;
    if (xml === null || !xml.text.includes(from.date)) return [];
    const splices = partSplices(nameElements(xml.tokens), from, to);
    return splices.length === 0 ? [] : [{ part: part.name, text: spliceXml(xml.text, splices) }];
  });
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`turned revisions: ${r.refusal.detail}`);
  return r.doc;
}
