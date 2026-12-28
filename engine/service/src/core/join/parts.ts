// The package of a joined file as it fills: the parts other files bring, each under a name no part has, the
// relationships that reach them, and the parts that take pieces of several files' own, as the body and the notes do.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { contentTypeOf, parseContentTypes, type ContentTypes } from "../opc/content-types.ts";
import {
  appendToRoot,
  CONTENT_TYPES_PART,
  nextPartName,
  packagePart,
  packageParts,
  registryEdits,
  relationshipsOf,
  replaceParts,
  rootChild,
  type NewRelationship,
  type PackageResult,
  type PartEdit,
  type Relationship,
} from "../opc/index.ts";
import { nameElements, type Named } from "../wml/index.ts";
import {
  attributesOf,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  spliceXml,
  tokenizeXml,
  TOKEN,
  type XmlSplice,
} from "../xml/index.ts";
import { opened } from "./source.ts";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/** The root tag of a part that takes elements of other files' parts, with the namespaces those bind. */
export class Root {
  private readonly bound: Map<string, string>;
  private readonly declared: string[] = [];
  private readonly ignorable: Set<string>;
  private readonly n: Named;

  constructor(n: Named) {
    this.n = n;
    const own = declarations(n);
    this.bound = own.bound;
    this.ignorable = own.ignorable;
  }

  /** Takes the namespaces of another file's part; what its elements must declare themselves, a prefix being taken here. */
  admit(from: Named): string {
    const { bound, ignorable } = declarations(from);
    let own = "";
    for (const [prefix, uri] of bound) {
      const here = this.bound.get(prefix);
      if (here === uri) continue;
      const as = ` xmlns${prefix === "" ? "" : `:${prefix}`}="${escapeAttribute(uri)}"`;
      if (here === undefined && prefix !== "") {
        this.bound.set(prefix, uri);
        this.declared.push(as);
      } else own += as;
    }
    const here = [...ignorable].filter((p) => this.bound.get(p) === bound.get(p));
    for (const p of here) this.ignorable.add(p);
    const apart = [...ignorable].filter((p) => !here.includes(p));
    return apart.length === 0 ? own : `${own} xmlns:mc="${MC}" mc:Ignorable="${apart.join(" ")}"`;
  }

  /** Whether markup of another file's part names a namespace that this one has not, or has under another prefix. */
  lacks(from: Named, xml: string): boolean {
    const { bound } = declarations(from);
    const names = [...xml.matchAll(/<([\w.-]+):|\s([\w.-]+):[\w.-]+=|\s(?:Requires|Ignorable)="([^"]*)"/gu)].flatMap((m) => m[1] ?? m[2] ?? (m[3] ?? "").split(/\s+/u));
    return [...new Set(names)].some((p) => bound.has(p) && this.bound.get(p) !== bound.get(p));
  }

  /** The splices that give the root tag its new namespaces. */
  splices(): XmlSplice[] {
    const { t } = this.n;
    const at = t.nameEnd[t.root] ?? 0;
    const old = attributesOf(t, t.root).find((a) => a.name.endsWith(":Ignorable"));
    const names = [...this.ignorable].join(" ");
    const add = (text: string): XmlSplice => ({ from: at, to: at, text });
    if (old !== undefined) return [add(this.declared.join("")), { from: old.valueStart, to: old.valueEnd, text: names }];
    const mc = [...this.bound].find(([p, uri]) => uri === MC && p !== "")?.[0];
    const said = names === "" ? "" : `${mc === undefined ? ` xmlns:mc="${MC}"` : ""} ${mc ?? "mc"}:Ignorable="${names}"`;
    return [add(`${this.declared.join("")}${said}`)];
  }
}

function declarations(n: Named): { bound: Map<string, string>; ignorable: Set<string> } {
  const bound = new Map<string, string>();
  const ignorable = new Set<string>();
  for (const a of attributesOf(n.t, n.t.root)) {
    if (a.name === "xmlns") bound.set("", decodeAttribute(a.raw));
    else if (a.name.startsWith("xmlns:")) bound.set(a.name.slice(6), decodeAttribute(a.raw));
    else if (a.name.endsWith(":Ignorable")) for (const p of a.raw.split(/\s+/u)) if (p !== "") ignorable.add(p);
  }
  return { bound, ignorable };
}

/** An element's markup with attributes more on its tag. */
export const withAttributes = (xml: string, more: string): string =>
  more === "" ? xml : xml.replace(/^<[^\s/>]+/u, (tag) => tag + more);

/** A part of the joined file whose root holds elements of several files, in order. */
export class Shared {
  readonly name: PartName;
  private readonly n: Named;
  private readonly root: Root;
  private readonly added: string[] = [];

  constructor(name: PartName, n: Named) {
    this.name = name;
    this.n = n;
    this.root = new Root(n);
  }

  admit(from: Named): string {
    return this.root.admit(from);
  }

  add(...xml: readonly string[]): void {
    this.added.push(...xml);
  }

  get touched(): boolean {
    return this.added.length > 0;
  }

  text(): string {
    const { t } = this.n;
    const inner = this.added.join("");
    const end = t.start[t.pair[t.root] ?? t.root] ?? 0;
    const last = t.kind[t.root] === TOKEN.empty ? opened(this.n, t.root, inner) : { from: end, to: end, text: inner };
    return spliceXml(t.source, [...this.root.splices(), last]);
  }
}

/** The end of a part name: its folder, its name without the number at its end, and its extension. */
function nameParts(part: string): { readonly dir: string; readonly stem: string; readonly ext: string } {
  const slash = part.lastIndexOf("/") + 1;
  const dot = part.lastIndexOf(".");
  const end = dot > slash ? dot : part.length;
  return { dir: part.slice(0, slash), stem: part.slice(slash, end).replace(/\d+$/u, "") || "part", ext: part.slice(end + 1) || "bin" };
}

/** The joined file's package while it fills. */
export class Filling {
  readonly doc: OpenDocument;
  private readonly types: ContentTypes;
  private readonly edits = new Map<PartName, PartEdit>();
  private readonly links = new Map<PartName, NewRelationship[]>();
  private readonly relIds = new Map<PartName, Set<string>>();
  private readonly fresh: { part: PartName; type: string }[] = [];
  private readonly names: Set<string>;
  /** The parts `once` put, by their size. */
  private readonly media = new Map<number, { readonly bytes: Uint8Array; readonly type: string | null; readonly part: PartName }[]>();

  constructor(doc: OpenDocument) {
    this.doc = doc;
    this.names = new Set(packageParts(doc).map((p) => p.name.toLowerCase()));
    const read = packagePart(doc, CONTENT_TYPES_PART)?.xml ?? null;
    const types = read === null ? null : parseContentTypes(read.tokens);
    this.types = types?.ok === true ? types.types : { defaults: new Map(), named: new Map() };
  }

  /** A name for a part another file has as `was`: that one where it is free. */
  name(was: PartName): PartName {
    const { dir, stem, ext } = nameParts(was);
    const free = !this.names.has(was.toLowerCase());
    const now = free ? was : nextPartName(this.doc, dir, stem, ext, this.names);
    this.names.add(now.toLowerCase());
    return now;
  }

  put(edit: PartEdit, type: string | null): void {
    this.edits.set(edit.part, edit);
    if (type !== null && packagePart(this.doc, edit.part) === undefined && contentTypeOf(this.types, edit.part)?.toLowerCase() !== type.toLowerCase())
      this.fresh.push({ part: edit.part, type });
  }

  /** A picture or another part with no parts of its own, once in the file however many files hold it. */
  once(was: PartName, bytes: Uint8Array, type: string | null): PartName {
    const alike = this.media.get(bytes.length) ?? [];
    const had = alike.find((m) => m.type === type && m.bytes.every((b, k) => b === bytes[k]));
    if (had !== undefined) return had.part;
    const part = this.name(was);
    this.media.set(bytes.length, [...alike, { bytes, type, part }]);
    this.put({ part, bytes }, type);
    return part;
  }

  /** A relationship of a part to another, or to an address; the id it has there. `id`: the one it keeps. */
  link(source: PartName, to: { readonly type: string; readonly part: PartName } | { readonly type: string; readonly url: string }, id?: string): string {
    const used = this.relIds.get(source) ?? new Set(relationshipsOf(this.doc, source).map((r) => r.id));
    this.relIds.set(source, used);
    let k = used.size + 1;
    while (id === undefined && used.has(`rId${k}`)) k++;
    const own = id ?? `rId${k}`;
    used.add(own);
    this.links.set(source, [...(this.links.get(source) ?? []), { ...to, id: own }]);
    return own;
  }

  finish(): PackageResult {
    const groups = [...this.links].map(([source, also]) => ({ source, fresh: [], also }));
    const { edits } = registryEdits(this.doc, groups);
    const types = packagePart(this.doc, CONTENT_TYPES_PART)?.xml?.tokens ?? null;
    const overrides = this.fresh
      .map((f) => rootChild(types, "Override", `PartName="${escapeAttribute(f.part)}" ContentType="${escapeAttribute(f.type)}"`))
      .join("");
    const typed = types === null || overrides === "" ? [] : [{ part: CONTENT_TYPES_PART, text: spliceXml(types.source, [appendToRoot(types, overrides)]) }];
    return replaceParts(this.doc, [...this.edits.values(), ...edits, ...typed]);
  }
}

/** Where a relationship leads, as one to add. */
export const leadsTo = (r: Relationship, part: PartName | null): { type: string; part: PartName } | { type: string; url: string } =>
  r.external || part === null ? { type: r.type, url: r.target } : { type: r.type, part };

/** The start tag of an element, open where it is empty, and its end tag. */
export function tagsOf(n: Named, el: number): { readonly open: string; readonly close: string } {
  const { t } = n;
  const tag = t.source.slice(t.start[el] ?? 0, t.start[el + 1] ?? 0);
  const name = t.source.slice((t.start[el] ?? 0) + 1, t.nameEnd[el] ?? 0);
  return { open: t.kind[el] === TOKEN.empty ? tag.replace(/\s*\/>$/u, ">") : tag, close: `</${name}>` };
}

export const elementText = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};

/** Markup written here as a part's elements named, for one the files' own parts lack. */
export function namedXml(text: string): Named {
  const r = tokenizeXml(text);
  if (!r.ok) throw new RangeError(r.fault.detail);
  return nameElements(r.tokens);
}
