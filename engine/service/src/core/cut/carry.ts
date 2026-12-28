// What a change brought into a small file, on its way into the long one: ids that are free there, the pictures, addresses
// and other parts its markup leads to, its new lists and styles. What the small file had before stands in the long file
// already, under the same id, but for what a line led to that was taken out there: nothing of that is left.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { idsAt, Taken, type IdKind } from "../join/ids.ts";
import { ListIds } from "../join/lists.ts";
import { Filling, leadsTo, namedXml, Root, withAttributes } from "../join/parts.ts";
import { opened, Source } from "../join/source.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf, type PackageResult } from "../opc/index.ts";
import { attr, child, children, nameElements, namedPart, placesOf, relTypeIs, wVal, type Named } from "../wml/index.ts";
import { attributesOf, elementRange, escapeAttribute, localName, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";
import { markupOf } from "./align.ts";
import type { MoreList } from "./lists.ts";
import { oncePerPart } from "./units.ts";

const plain = (value: string): string => (/^-?\d+$/u.test(value) ? `${Number(value)}` : value.toUpperCase());
const keyOf = (kind: IdKind, value: string): string => `${kind} ${plain(value)}`;

/**
 * What has one name in a small file and another in the long one, since a change brought it there: `what` is a kind of id,
 * "part", or a part of the small file, of whose relationships it is one.
 */
export interface Renamed {
  readonly what: string;
  readonly cut: string;
  readonly of: string;
}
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

/** A part whose root can take elements: one closed in one tag, as a part with nothing in it may be, is opened. */
export function openRoot(n: Named): Named {
  if (n.t.kind[n.t.root] !== TOKEN.empty) return n;
  return namedXml(spliceXml(n.t.source, [opened(n, n.t.root, "")]));
}

export class Carry {
  readonly fill: Filling;
  private readonly long: OpenDocument;
  private readonly small: OpenDocument;
  private readonly now: OpenDocument;
  private readonly was: readonly ReadonlySet<string>[];
  /** Names in the long file: of what earlier changes brought there, and of what this one brings. */
  private readonly before = new Map<string, string>();
  private readonly fresh = new Map<string, string>();
  private taken: Taken | null = null;
  private readonly turned = new Map<PartName, ReadonlySet<string>>();
  /** The lists of the small file whose number is another in the long one, and the definitions. */
  private readonly lists = new Map<number, number>();
  private readonly definitions = new Map<string, string>();
  private readonly abstracts: string[] = [];
  /** The bookmarks that the small file has now, by their names. */
  private readonly marked: ReadonlySet<string>;
  private readonly nums: string[] = [];

  /**
   * `lists`: those the small file has beside the long one's, each by the one its items are of there; `renamed`: what else
   * changes before this one brought into the long file under another name.
   */
  constructor(long: OpenDocument, small: OpenDocument, { lists, renamed }: { readonly lists: readonly Pick<MoreList, "numId" | "from">[]; readonly renamed: readonly Renamed[] }, now: OpenDocument) {
    this.long = long;
    this.small = small;
    for (const { what, cut, of } of renamed) {
      const has = what === "part" ? packagePart(small, cut) !== undefined : !what.startsWith("/") || relationshipsOf(small, what as PartName).some((r) => r.id === cut);
      if (has) this.before.set(`${what} ${cut}`, of);
    }
    this.now = now;
    this.marked = new Set(partsNamed(now).flatMap((n) => placesOf(n, "w:bookmarkStart").map((at) => attr(n, at, "w", "name") ?? "")));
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

  /** What the small file has now that has another name in the long one. */
  renamed(): Renamed[] {
    return [...new Map([...this.before, ...this.fresh])].flatMap(([key, of]) => {
      const [what = "", cut = ""] = [key.slice(0, key.indexOf(" ")), key.slice(key.indexOf(" ") + 1)];
      return cut === of || (!what.startsWith("/") && cut === plain(of)) ? [] : [{ what, cut, of }];
    });
  }

  /** Says that an id of the small file is one that the long file has already, whatever it was given at first. */
  is(kind: IdKind, value: string, of: string): void {
    this.fresh.set(keyOf(kind, value), of);
  }

  /** What a part of the small file is called in the long one. */
  partOf(part: PartName): PartName {
    const key = `part ${part}`;
    return (this.fresh.get(key) ?? this.before.get(key) ?? part) as PartName;
  }

  /** What an id of the small file is in the long one: itself, or for a new one that is taken there a free one. */
  id(kind: IdKind, value: string): string {
    const key = keyOf(kind, value);
    const known = this.fresh.get(key);
    if (known !== undefined) return known;
    if (kind === "store" || this.was.some((ids) => ids.has(key))) return this.before.get(key) ?? value;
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
      // A link names a bookmark, which can be on a line that the small file has not.
      for (const x of idsAt(n, i)) if (x.kind !== "bookmark" || name === "w:bookmarkStart" || this.marked.has(x.value)) to(x, x.value, this.id(x.kind, x.value));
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

  /** Whether an element names a relationship that leads elsewhere now, by the id that it had: its own markup is the same. */
  leadsElsewhere(part: PartName, n: Named, el: number): boolean {
    let ids = this.turned.get(part);
    if (ids === undefined) {
      const had = new Map(relationshipsOf(this.small, part).map((r) => [r.id, r] as const));
      ids = new Set(relationshipsOf(this.now, part).flatMap((r) => (had.has(r.id) && !(had.get(r.id)?.type === r.type && had.get(r.id)?.target === r.target) ? [r.id] : [])));
      this.turned.set(part, ids);
    }
    if (ids.size === 0) return false;
    for (let i = el; i <= (n.t.pair[el] ?? el); i++) {
      if ((n.name[i] ?? "") === "") continue;
      for (const a of attributesOf(n.t, i)) if (ids.has(a.raw) && n.scope[i]?.get(a.name.slice(0, Math.max(0, a.name.indexOf(":")))) === "r") return true;
    }
    return false;
  }

  /** The id a relationship of a part has in the long file, brought there with what it leads to where it is new. */
  private relation(part: PartName, id: string): string {
    const key = `${part} ${id}`;
    const known = this.fresh.get(key);
    if (known !== undefined) return known;
    const [r, had] = [this.now, this.small].map((doc) => relationshipsOf(doc, part).find((x) => x.id === id));
    // One that the small file had is the long file's, and so is what it leads to, where that has it still; any other is new, whatever its id.
    const there = this.before.get(key) ?? id;
    if (r === undefined || (had !== undefined && r.type === had.type && r.target === had.target && this.isThere(part, there, r))) return there;
    const own = this.fill.link(this.partOf(part), leadsTo(r, r.part === null ? null : this.brought(r.part)));
    this.fresh.set(key, own);
    return own;
  }

  /** Whether a part of the long file has a relationship under this id that leads where one of the small file does. */
  private isThere(part: PartName, id: string, r: { readonly type: string; readonly target: string; readonly part: PartName | null }): boolean {
    const own = relationshipsOf(this.long, this.partOf(part)).find((x) => x.id === id);
    return own !== undefined && own.type === r.type && (r.part === null ? own.target === r.target : own.part === this.partOf(r.part));
  }

  /** A new part, and what it leads to; its own markup names those by the ids it has. */
  private brought(part: PartName): PartName {
    if (this.fresh.has(`part ${part}`) || (packagePart(this.small, part) !== undefined && packagePart(this.long, this.partOf(part)) !== undefined)) return this.partOf(part);
    const held = packagePart(this.now, part);
    const read = partBytes(this.now, part);
    if (held === undefined || read?.ok !== true) return part;
    const links = relationshipsOf(this.now, part);
    if (links.length === 0) {
      const own = this.fill.once(part, read.bytes, held.contentType);
      this.fresh.set(`part ${part}`, own);
      return own;
    }
    const own = this.fill.name(part);
    this.fresh.set(`part ${part}`, own);
    for (const r of links) this.fill.link(own, leadsTo(r, r.part === null ? null : this.brought(r.part)), r.id);
    this.fill.put({ part: own, bytes: read.bytes }, held.contentType);
    return own;
  }

  /** A part the long file has none of, whole, related to the body as in the small one. */
  part(part: PartName, text: string): void {
    const own = this.fill.name(part);
    this.fresh.set(`part ${part}`, own);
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
  finish(): PackageResult {
    const [had, now, sheet] = [this.small, this.now, this.long].map((doc) => servingPart(doc, "styles"));
    if (now && had && sheet && had.n.t.source !== now.n.t.source) {
      const long = { part: sheet.part, n: openRoot(sheet.n) };
      const by = (n: Named): Map<string, number> => new Map(children(n, n.t.root).flatMap((c) => (n.name[c] === "w:style" ? [[attr(n, c, "w", "styleId") ?? "", c] as const] : [])));
      const [before, there] = [by(had.n), by(long.n)];
      const splices: XmlSplice[] = [];
      const root = new Root(long.n);
      const more = root.admit(now.n);
      const end = long.n.t.start[long.n.t.pair[long.n.t.root] ?? long.n.t.root] ?? 0;
      for (const [id, el] of by(now.n)) {
        const [old, own] = [before.get(id), there.get(id)];
        const text = (): string => withAttributes(this.text(now.part, now.n, el), more);
        if (own === undefined) splices.push({ from: end, to: end, text: text() });
        else if (old !== undefined && markupOf(had.n, old) !== markupOf(now.n, el)) splices.push({ ...elementRange(long.n.t, own), text: text() });
      }
      if (splices.length > 0) this.fill.put({ part: long.part, text: spliceXml(long.n.t.source, [...root.splices(), ...splices]) }, null);
    }
    this.finishLists();
    const [set, setNow, setLong] = [this.small, this.now, this.long].map((doc) => servingPart(doc, "settings"));
    if (set && setNow && setLong && set.n.t.source !== setNow.n.t.source) this.fill.put({ part: setLong.part, text: this.settings(set.n, setNow, openRoot(setLong.n)) }, null);
    return this.fill.finish();
  }

  /** The long file's settings with those that a change made others in the small one's, which lack what the cut left out. */
  private settings(had: Named, now: { readonly part: PartName; readonly n: Named }, long: Named): string {
    const [kids, own] = [children(now.n, now.n.t.root), children(long, long.t.root)];
    const root = new Root(long);
    const more = root.admit(now.n);
    const markup = (n: Named, name: string): string => children(n, n.t.root).flatMap((c) => (n.name[c] === name ? [markupOf(n, c)] : [])).join("");
    const names = new Set([had, now.n].flatMap((n) => children(n, n.t.root).map((c) => n.name[c] ?? "")));
    const changed = new Set([...names].filter((name) => markup(had, name) !== markup(now.n, name)));
    const splices = own.flatMap((c): XmlSplice[] => (changed.has(long.name[c] ?? "") ? [{ ...elementRange(long.t, c), text: "" }] : []));
    const end = long.t.start[long.t.pair[long.t.root] ?? long.t.root] ?? 0;
    for (const [k, el] of kids.entries()) {
      if (!changed.has(now.n.name[el] ?? "")) continue;
      // Settings stand in an order of their own: a new one goes before the next that both files have.
      const next = kids.slice(k + 1).map((c) => own.find((x) => long.name[x] === now.n.name[c] && !changed.has(long.name[x] ?? ""))).find((x) => x !== undefined);
      const at = next === undefined ? end : (long.t.start[next] ?? end);
      splices.push({ from: at, to: at, text: withAttributes(this.text(now.part, now.n, el), more) });
    }
    return spliceXml(long.t.source, [...root.splices(), ...splices]);
  }

  private finishLists(): void {
    if (this.nums.length === 0) return;
    const [long, now] = [servingPart(this.long, "numbering"), servingPart(this.now, "numbering")];
    if (now === null) return;
    const n = openRoot((long ?? now).n);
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
