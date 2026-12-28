// What a change brought into a small file, on its way into the long one: ids that are free there, the pictures, addresses
// and other parts its markup leads to, its new lists and styles. What the small file had before stands in the long file
// already, under the same id.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { idsAt, Taken, type IdKind } from "../join/ids.ts";
import { ListIds } from "../join/lists.ts";
import { Filling, leadsTo } from "../join/parts.ts";
import { Source } from "../join/source.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf, type PackageResult } from "../opc/index.ts";
import { attr, child, children, nameElements, namedPart, relTypeIs, wVal, type Named } from "../wml/index.ts";
import { attributesOf, escapeAttribute, localName, spliceXml, type XmlSplice } from "../xml/index.ts";
import { markupOf } from "./align.ts";
import type { MoreList } from "./lists.ts";
import { oncePerPart } from "./units.ts";

const keyOf = (kind: IdKind, value: string): string => `${kind} ${/^-?\d+$/u.test(value) ? Number(value) : value.toUpperCase()}`;
const idsIn = oncePerPart((n): ReadonlySet<string> => {
  const out = new Set<string>();
  for (let i = 0; i < n.t.count; i++) for (const { kind, value } of idsAt(n, i)) out.add(keyOf(kind, value));
  return out;
});
const partsNamed = (doc: OpenDocument): Named[] => packageParts(doc).flatMap((p) => (p.xml === null ? [] : [nameElements(p.xml.tokens)]));

/** The part a file's body is related to by a kind, and its elements. */
export function servingPart(doc: OpenDocument, kind: Parameters<typeof relTypeIs>[1]): { readonly part: PartName; readonly n: Named } | null {
  const part = relationshipsOf(doc, mainDocumentPart(doc)).find((r) => relTypeIs(r.type, kind))?.part ?? null;
  const n = namedPart(doc, part);
  return part === null || n === null ? null : { part, n };
}

export class Carry {
  readonly fill: Filling;
  private readonly long: OpenDocument;
  private readonly now: OpenDocument;
  private readonly was: readonly ReadonlySet<string>[];
  private readonly fresh = new Map<string, string>();
  private taken: Taken | null = null;
  private readonly rels = new Map<string, string>();
  private readonly parts = new Map<PartName, PartName>();
  /** The lists of the small file whose number is another in the long one, and the definitions. */
  private readonly lists = new Map<number, number>();
  private readonly definitions = new Map<string, string>();
  private readonly abstracts: string[] = [];
  private readonly nums: string[] = [];

  /** `lists`: those the small file has beside the long one's, each by the one its items are of there. */
  constructor(long: OpenDocument, small: OpenDocument, lists: readonly Pick<MoreList, "numId" | "from">[], now: OpenDocument) {
    this.long = long;
    this.now = now;
    this.fill = new Filling(long);
    this.was = partsNamed(small).map(idsIn);
    const [own, there] = [small, long].map((doc) => definitionsOf(doc));
    for (const { numId, from } of lists) {
      this.lists.set(numId, from);
      const [copy, of] = [own?.get(numId), there?.get(from)];
      if (copy !== undefined && of !== undefined) this.definitions.set(copy, of);
    }
    const had = servingPart(small, "numbering")?.n;
    for (const c of had === undefined ? [] : children(had, had.t.root)) {
      const own = had?.name[c] === "w:num" ? attr(had, c, "w", "numId") : undefined;
      if (own !== undefined && !this.lists.has(Number(own))) this.lists.set(Number(own), Number(own));
      const definition = had?.name[c] === "w:abstractNum" ? attr(had, c, "w", "abstractNumId") : undefined;
      if (definition !== undefined && !this.definitions.has(definition)) this.definitions.set(definition, definition);
    }
  }

  /** The lists the small file has now that have another number in the long one. */
  others(): { readonly numId: number; readonly from: number }[] {
    return [...this.lists].flatMap(([numId, from]) => (numId === from ? [] : [{ numId, from }]));
  }

  /** What an id of the small file is in the long one: itself, or for a new one that is taken there a free one. */
  id(kind: IdKind, value: string): string {
    const key = keyOf(kind, value);
    const known = this.fresh.get(key);
    if (known !== undefined) return known;
    if (kind === "store" || this.was.some((ids) => ids.has(key))) return value;
    if (this.taken === null) {
      this.taken = new Taken();
      this.taken.take(partsNamed(this.long));
    }
    const own = this.taken.free(kind, value);
    this.fresh.set(key, own);
    return own;
  }

  /** The splices that make an element of a part of the small file one of the same part of the long file. */
  splices(part: PartName, n: Named, el: number): XmlSplice[] {
    const out: XmlSplice[] = [];
    const to = (at: { readonly from: number; readonly to: number }, was: string, now: string): void => {
      if (was !== now) out.push({ from: at.from, to: at.to, text: escapeAttribute(now, '"') });
    };
    for (let i = el; i <= (n.t.pair[el] ?? el); i++) {
      const name = n.name[i] ?? "";
      if (name === "") continue;
      for (const x of idsAt(n, i)) to(x, x.value, this.id(x.kind, x.value));
      for (const a of attributesOf(n.t, i)) {
        const colon = a.name.indexOf(":");
        const at = { from: a.valueStart, to: a.valueEnd };
        if (colon >= 0 && n.scope[i]?.get(a.name.slice(0, colon)) === "r") to(at, a.raw, this.relation(part, a.raw));
        if (name === "w:numId" && localName(a.name) === "val") to(at, a.raw, `${this.list(Number(a.raw))}`);
      }
    }
    return out;
  }

  text(part: PartName, n: Named, el: number, more: readonly XmlSplice[] = []): string {
    const source = new Source(n);
    // What `more` writes anew is not looked at beside.
    source.add(this.splices(part, n, el).filter((s) => !more.some((m) => m.from <= s.from && s.to <= m.to && m.from < m.to)));
    source.add(more);
    return source.element(el);
  }

  /** The id a relationship of a part has in the long file, brought there with what it leads to where it is new. */
  private relation(part: PartName, id: string): string {
    const key = `${part} ${id}`;
    const known = this.rels.get(key);
    if (known !== undefined) return known;
    const r = relationshipsOf(this.now, part).find((x) => x.id === id);
    const there = relationshipsOf(this.long, part).find((x) => x.id === id);
    const same = r !== undefined && there !== undefined && r.type === there.type && r.target === there.target;
    const own = r === undefined || same ? id : this.fill.link(part, leadsTo(r, r.part === null ? null : this.brought(r.part)));
    this.rels.set(key, own);
    return own;
  }

  /** A new part, and what it leads to; its own markup names those by the ids it has. */
  private brought(part: PartName): PartName {
    const known = this.parts.get(part);
    if (known !== undefined) return known;
    const held = packagePart(this.now, part);
    const read = partBytes(this.now, part);
    if (held === undefined || read?.ok !== true) return part;
    const links = relationshipsOf(this.now, part);
    if (links.length === 0) {
      const own = this.fill.once(part, read.bytes, held.contentType);
      this.parts.set(part, own);
      return own;
    }
    const own = this.fill.name(part);
    this.parts.set(part, own);
    for (const r of links) this.fill.link(own, leadsTo(r, r.part === null ? null : this.brought(r.part)), r.id);
    this.fill.put({ part: own, bytes: read.bytes }, held.contentType);
    return own;
  }

  /** A part the long file has none of, whole, related to the body as in the small one. */
  part(part: PartName, text: string): void {
    const own = this.fill.name(part);
    const type = relationshipsOf(this.now, mainDocumentPart(this.now)).find((r) => r.part === part)?.type;
    if (type !== undefined) this.fill.link(mainDocumentPart(this.long), { type, part: own });
    this.fill.put({ part: own, text }, packagePart(this.now, part)?.contentType ?? null);
  }

  private list(numId: number): number {
    const known = this.lists.get(numId);
    const now = servingPart(this.now, "numbering")?.n;
    const el = now === undefined ? undefined : children(now, now.t.root).find((c) => now.name[c] === "w:num" && Number(attr(now, c, "w", "numId")) === numId);
    if (known !== undefined || now === undefined || el === undefined) return known ?? numId;
    const long = servingPart(this.long, "numbering")?.n ?? null;
    const ids = this.listIds(long);
    const own = Number(ids.next("w:num"));
    this.lists.set(numId, own);
    const link = child(now, el, "w:abstractNumId");
    const abstract = wVal(now, link) ?? "";
    let definition = this.definitions.get(abstract);
    if (definition === undefined) {
      definition = ids.next("w:abstractNum");
      this.definitions.set(abstract, definition);
      const at = children(now, now.t.root).find((c) => now.name[c] === "w:abstractNum" && attr(now, c, "w", "abstractNumId") === abstract);
      const nsid = at === undefined ? -1 : child(now, at, "w:nsid");
      if (at !== undefined)
        this.abstracts.push(new Source(now).element(at, [...valued(now, at, "abstractNumId", definition), ...(nsid < 0 ? [] : valued(now, nsid, "val", ids.nsid(`${definition} ${wVal(now, nsid) ?? ""}`)))]));
    }
    this.nums.push(new Source(now).element(el, [...valued(now, el, "numId", `${own}`), ...valued(now, link, "val", definition)]));
    return own;
  }
  private ids: ListIds | null = null;
  private listIds(long: Named | null): ListIds {
    if (this.ids === null) {
      this.ids = new ListIds();
      this.ids.hold(long);
    }
    return this.ids;
  }

  /** New styles, and those a change gave another look; new lists; the settings. */
  finish(small: OpenDocument): PackageResult {
    const [had, now, long] = [small, this.now, this.long].map((doc) => servingPart(doc, "styles"));
    if (now !== null && now !== undefined && had !== null && had !== undefined && long !== null && long !== undefined && had.n.t.source !== now.n.t.source) {
      const by = (n: Named): Map<string, number> => new Map(children(n, n.t.root).flatMap((c) => (n.name[c] === "w:style" ? [[attr(n, c, "w", "styleId") ?? "", c] as const] : [])));
      const [before, there] = [by(had.n), by(long.n)];
      const splices: XmlSplice[] = [];
      const end = long.n.t.start[long.n.t.pair[long.n.t.root] ?? long.n.t.root] ?? 0;
      for (const [id, el] of by(now.n)) {
        const [old, own] = [before.get(id), there.get(id)];
        if (own === undefined) splices.push({ from: end, to: end, text: markupOf(now.n, el) });
        else if (old !== undefined && markupOf(had.n, old) !== markupOf(now.n, el)) splices.push({ from: long.n.t.start[own] ?? 0, to: long.n.t.start[(long.n.t.pair[own] ?? own) + 1] ?? end, text: markupOf(now.n, el) });
      }
      if (splices.length > 0) this.fill.put({ part: long.part, text: spliceXml(long.n.t.source, splices) }, null);
    }
    this.finishLists();
    const [set, setNow, setLong] = [small, this.now, this.long].map((doc) => servingPart(doc, "settings"));
    if (set && setNow && setLong && set.n.t.source !== setNow.n.t.source) this.fill.put({ part: setLong.part, text: setNow.n.t.source }, null);
    return this.fill.finish();
  }

  private finishLists(): void {
    if (this.nums.length === 0) return;
    const [long, now] = [servingPart(this.long, "numbering"), servingPart(this.now, "numbering")];
    if (now === null) return;
    const { n } = long ?? now;
    const kids = children(n, n.t.root);
    const end = n.t.start[n.t.pair[n.t.root] ?? n.t.root] ?? 0;
    const at = (names: readonly string[]): number => n.t.start[kids.find((c) => names.includes(n.name[c] ?? "")) ?? -1] ?? end;
    if (long === null) return this.part(now.part, now.n.t.source);
    const [first, last] = [at(["w:num", "w:numIdMacAtCleanup"]), at(["w:numIdMacAtCleanup"])];
    this.fill.put({ part: long.part, text: spliceXml(n.t.source, [{ from: first, to: first, text: this.abstracts.join("") }, { from: last, to: last, text: this.nums.join("") }]) }, null);
  }
}

/** The definition of each list, by its number. */
function definitionsOf(doc: OpenDocument): Map<number, string> {
  const n = servingPart(doc, "numbering")?.n;
  return new Map(
    (n === undefined ? [] : children(n, n.t.root)).flatMap((c) =>
      n?.name[c] === "w:num" ? [[Number(attr(n, c, "w", "numId")), wVal(n, child(n, c, "w:abstractNumId")) ?? ""] as const] : [],
    ),
  );
}

function valued(n: Named, el: number, local: string, text: string): XmlSplice[] {
  const a = el < 0 ? undefined : attributesOf(n.t, el).find((x) => localName(x.name) === local);
  return a === undefined ? [] : [{ from: a.valueStart, to: a.valueEnd, text }];
}
