// The package side of one deck batch: splices on the parts it touches, the parts it adds, the relationships it adds
// and drops, and then every part no relationship reaches any more, found by a reference count over every
// relationship part and removed with its content-type override. Every other part is copied as its raw record, so it
// is byte-identical by construction. build() returns the package and the part list the effect guard holds the batch
// to.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  packagePart,
  packageParts,
  partKey,
  partXml,
  relationshipsOf,
  relationshipsPartOf,
  replaceParts,
  withoutParts,
  type PartEdit,
  type Relationship,
} from "../opc/index.ts";
import { appendToRoot, relativeTarget, rootChild, XML_DECLARATION } from "../opc/edits.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { attribute, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

export const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const relType = (last: string): string => `${REL_BASE}/${last}`;

export type RelTarget = { readonly part: PartName } | { readonly url: string };
interface RelAdd {
  readonly id: string;
  readonly type: string;
  readonly target: RelTarget;
}
interface Fresh {
  readonly text: string;
  /** The Override's content type; null where the extension's Default covers the part. */
  readonly contentType: string | null;
}

export type Built =
  | {
      readonly ok: true;
      readonly doc: OpenDocument;
      /** Every part the batch wrote, added or removed. */
      readonly parts: readonly PartName[];
      /** Parts removed because nothing reaches them any more, for the receipt. */
      readonly unreached: readonly PartName[];
    }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/** Every part the package reaches through relationships from its root. */
export function reachable(doc: OpenDocument): Set<string> {
  const seen = new Set<string>();
  const queue: (PartName | null)[] = [null];
  for (let source = queue.shift(); source !== undefined; source = queue.shift())
    for (const r of relationshipsOf(doc, source)) {
      if (r.part === null || seen.has(partKey(r.part))) continue;
      if (packagePart(doc, r.part) === undefined) continue;
      seen.add(partKey(r.part));
      queue.push(r.part);
    }
  return seen;
}

/** Every part of the package but its content types and relationships. */
const partsOf = (doc: OpenDocument): Set<string> =>
  new Set(
    packageParts(doc)
      .map((p) => partKey(p.name))
      .filter((k) => k !== partKey(CONTENT_TYPES_PART) && !k.endsWith(".rels")),
  );

const q = (v: string): string => `"${escapeAttribute(v, '"')}"`;

export class PartPlan {
  readonly doc: OpenDocument;
  private readonly splices = new Map<PartName, XmlSplice[]>();
  /** What is done to a part's text once its splices are in it, in the order asked. */
  private readonly after = new Map<PartName, ((xml: string) => string)[]>();
  private readonly fresh = new Map<PartName, Fresh>();
  /** New parts copied as their bytes: a duplicated slide's chart workbook or OLE object. */
  private readonly copies = new Map<PartName, { bytes: Uint8Array; contentType: string | null }>();
  private readonly adds = new Map<string, { source: PartName | null; rels: RelAdd[] }>();
  private readonly drops = new Map<string, { source: PartName | null; ids: Set<string> }>();
  private readonly ids = new Map<string, Set<string>>();

  constructor(doc: OpenDocument) {
    this.doc = doc;
  }

  /** A part's tokens: an existing XML part of the package. */
  tokens(part: PartName): XmlTokens {
    const read = partXml(this.doc, part);
    if (read === undefined || !read.ok) throw new Error(`${part} is not an XML part of the deck`);
    return read.xml.tokens;
  }

  splice(part: PartName, s: XmlSplice): void {
    this.splices.set(part, [...(this.splices.get(part) ?? []), s]);
  }

  /** The part's text as `to` makes it of what the splices leave, or of a new part's. */
  reshape(part: PartName, to: (xml: string) => string): void {
    this.after.set(part, [...(this.after.get(part) ?? []), to]);
    if (!this.splices.has(part)) this.splices.set(part, []);
  }

  private shaped(part: PartName, xml: string): string {
    return (this.after.get(part) ?? []).reduce((text, to) => to(text), xml);
  }

  touched(part: PartName): boolean {
    return this.splices.has(part) || this.fresh.has(part);
  }

  add(name: PartName, text: string, contentType: string | null): void {
    this.fresh.set(name, { text, contentType });
  }

  copy(name: PartName, bytes: Uint8Array, contentType: string | null): void {
    this.copies.set(name, { bytes, contentType });
  }

  /** The parts copied as their bytes so far. */
  copied(): (readonly [PartName, Uint8Array])[] {
    return [...this.copies].map(([name, c]) => [name, c.bytes] as const);
  }

  isFresh(name: PartName): boolean {
    return this.fresh.has(name);
  }

  private used(source: PartName | null): Set<string> {
    const key = source === null ? "" : partKey(source);
    let s = this.ids.get(key);
    if (s === undefined) {
      s = new Set(relationshipsOf(this.doc, source).map((r) => r.id));
      this.ids.set(key, s);
    }
    return s;
  }

  /** A new relationship from source; its id one above the largest number any id of the source ends in, or `own`. */
  relate(source: PartName | null, type: string, target: RelTarget, own?: string): string {
    const used = this.used(source);
    let top = 0;
    for (const id of used) {
      const m = /(\d+)$/u.exec(id);
      if (m !== null) top = Math.max(top, Number(m[1]));
    }
    const id = own ?? `rId${top + 1}`;
    used.add(id);
    const key = source === null ? "" : partKey(source);
    const entry = this.adds.get(key) ?? { source, rels: [] };
    entry.rels.push({ id, type, target });
    this.adds.set(key, entry);
    return id;
  }

  /** A relationship of source led to another part, or to an address, under the id its markup names. */
  retarget(source: PartName | null, r: Pick<Relationship, "id" | "type">, to: PartName | RelTarget): void {
    this.unrelate(source, r.id);
    this.used(source).add(r.id);
    const key = source === null ? "" : partKey(source);
    const entry = this.adds.get(key) ?? { source, rels: [] };
    entry.rels.push({ id: r.id, type: r.type, target: typeof to === "string" ? { part: to } : to });
    this.adds.set(key, entry);
  }

  unrelate(source: PartName | null, id: string): void {
    const key = source === null ? "" : partKey(source);
    const entry = this.drops.get(key) ?? { source, ids: new Set<string>() };
    entry.ids.add(id);
    this.drops.set(key, entry);
  }

  private relsText(source: PartName | null): string | null {
    const key = source === null ? "" : partKey(source);
    const add = this.adds.get(key)?.rels ?? [];
    const drop = this.drops.get(key)?.ids ?? new Set<string>();
    if (add.length === 0 && drop.size === 0) return null;
    const read = partXml(this.doc, relationshipsPartOf(source));
    const had = read?.ok === true ? read.xml.tokens : null;
    const xml = add
      .map((a) => {
        const target =
          "url" in a.target
            ? `Target=${q(a.target.url)} TargetMode="External"`
            : `Target=${q(source === null ? a.target.part.slice(1) : relativeTarget(source, a.target.part))}`;
        return rootChild(had, "Relationship", `Id="${a.id}" Type="${a.type}" ${target}`);
      })
      .join("");
    if (had === null)
      return `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xml}</Relationships>`;
    const t = had;
    const cuts: XmlSplice[] = childElements(t, t.root).flatMap((i) => {
      const id = localName(tagName(t, i)) === "Relationship" ? attribute(t, i, "Id") : undefined;
      if (id === undefined || !drop.has(id)) return [];
      const r = elementRange(t, i);
      return [{ from: r.from, to: r.to, text: "" }];
    });
    return spliceXml(t.source, [...cuts, ...(xml === "" ? [] : [appendToRoot(t, xml)])]);
  }

  private edits(): PartEdit[] {
    const out: PartEdit[] = [];
    for (const [part, s] of this.splices) {
      if (this.fresh.has(part)) continue;
      out.push({ part, text: this.shaped(part, spliceXml(this.tokens(part).source, s)) });
    }
    for (const [part, f] of this.fresh) out.push({ part, text: this.shaped(part, f.text) });
    for (const [part, c] of this.copies) out.push({ part, bytes: c.bytes });
    const sources = new Map<string, PartName | null>();
    for (const [k, v] of [...this.adds, ...this.drops]) sources.set(k, v.source);
    for (const source of sources.values()) {
      const text = this.relsText(source);
      if (text !== null) out.push({ part: relationshipsPartOf(source), text });
    }
    return out;
  }

  /** [Content_Types].xml with Overrides for new parts and without those of removed parts. */
  private typesEdit(doc: OpenDocument, gone: ReadonlySet<string>): PartEdit | null {
    const read = partXml(doc, CONTENT_TYPES_PART);
    if (read === undefined || !read.ok) return null;
    const t = read.xml.tokens;
    const cuts: XmlSplice[] = childElements(t, t.root).flatMap((i) => {
      const name =
        localName(tagName(t, i)) === "Override" ? attribute(t, i, "PartName") : undefined;
      if (name === undefined || !gone.has(partKey(name))) return [];
      const r = elementRange(t, i);
      return [{ from: r.from, to: r.to, text: "" }];
    });
    const overrides = [...this.fresh, ...this.copies]
      .filter(([, f]) => f.contentType !== null)
      .map(([name, f]) =>
        rootChild(t, "Override", `PartName=${q(name)} ContentType="${f.contentType ?? ""}"`),
      )
      .join("");
    // A file whose every relationships part is listed by its own name gets the type of all, or a new one has none.
    const isListed = childElements(t, t.root).some((i) => localName(tagName(t, i)) === "Default" && attribute(t, i, "Extension")?.toLowerCase() === "rels");
    const rels = isListed ? "" : rootChild(t, "Default", 'Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"');
    if (cuts.length === 0 && overrides === "") return null;
    const add = overrides + rels === "" ? [] : [appendToRoot(t, overrides + rels)];
    return { part: CONTENT_TYPES_PART, text: spliceXml(t.source, [...cuts, ...add]) };
  }

  /** `strays`: every part no relationship reaches goes, also one that none reached before the batch. */
  build(strays = false): Built {
    const edits = this.edits();
    const first = replaceParts(this.doc, edits);
    if (!first.ok) return first;
    const before = strays ? partsOf(this.doc) : reachable(this.doc);
    const after = reachable(first.doc);
    const lost = [...before].filter((k) => !after.has(k));
    const names = lost.flatMap((k) => {
      const part = packagePart(this.doc, k)?.name;
      if (part === undefined) return [];
      const rels = relationshipsPartOf(part);
      return packagePart(first.doc, rels) === undefined ? [part] : [part, rels];
    });
    const gone = new Set(names.map(partKey));
    const types = this.typesEdit(first.doc, gone);
    const second = types === null ? first : replaceParts(first.doc, [types]);
    if (!second.ok) return second;
    const third = names.length === 0 ? second : withoutParts(second.doc, names);
    if (!third.ok) return third;
    const parts = new Set<PartName>([...edits.map((e) => e.part), ...names]);
    if (types !== null) parts.add(CONTENT_TYPES_PART);
    return {
      ok: true,
      doc: third.doc,
      parts: [...parts],
      unreached: names.filter((n) => !n.endsWith(".rels")),
    };
  }
}
