// Comments of theirs brought onto now's slides, each under its own author and date, of the kind it was written in, an
// answer under the one it answers. An author now does not know is listed there.
import type { PartName } from "@agentic-office/types";
import type { CommentAt, CommentDiff } from "../deck-compare/comments.ts";
import { relKind, type DeckSide } from "../deck-compare/side.ts";
import { XML_DECLARATION } from "../opc/edits.ts";
import { relationshipsOf } from "../opc/index.ts";
import { attr } from "../pml/xml.ts";
import { childElements, elementRange, tokenText } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Merge } from "./merge.ts";
import { childNamed } from "./edit.ts";

const authorsPart = (s: DeckSide, kind: CommentAt["kind"]): PartName | null =>
  relationshipsOf(s.doc, s.deck.part).find((r) => r.part !== null && relKind(r.type) === (kind === "new" ? "authors" : "commentAuthors"))?.part ?? null;
const commentRel = (s: DeckSide, slide: PartName, kind: CommentAt["kind"]) =>
  relationshipsOf(s.doc, slide).find((r) => r.part !== null && relKind(r.type) === "comments" && (r.type.includes("/2018/") === (kind === "new")));

export class Comments {
  readonly #m: Merge;
  /** Theirs' authors by their ids in now, of each kind. */
  readonly #authors = new Map<string, string>();
  readonly #lastIdx = new Map<string, number>();
  /** The part of now's new comments on a slide, as it is written so far. */
  readonly #fresh = new Map<PartName, { readonly root: string; readonly end: string; readonly items: string[]; readonly name: PartName; readonly from: PartName }>();
  readonly #freshAuthors = new Map<string, string[]>();
  #ids = 0;

  constructor(m: Merge) {
    this.#m = m;
  }

  /** `slide`: now's; `shape`: a shape of theirs by its id there. */
  merge(c: CommentDiff, all: { readonly base: readonly CommentAt[]; readonly now: readonly CommentAt[]; readonly theirs: readonly CommentAt[] }, slide: PartName, shape: (id: number) => number): void {
    const act = this.#m.act(c, "comment");
    if (act === null) return;
    const find = (x: CommentAt | null): CommentAt | undefined =>
      x === null ? undefined : (all.now.find((n) => n.key === x.key && n.author === x.author) ?? all.now.find((n) => n.author === x.author && n.text === x.text));
    const [had, there] = [find(c.a), find(c.b)];
    const e = (x: CommentAt) => this.#m.edit(x.part);
    if (c.b === null) {
      if (had === undefined) return;
      // Somebody answered in now what theirs took out.
      const known = new Set(all.base.map((x) => x.key));
      const answered = all.now.some((x) => x.answers === had.key && !known.has(x.key));
      if (answered && !this.#m.clash(act, null)) return;
      e(had).cut(had.el);
      if (had.kind === "old") for (const x of all.now) if (x.answers === had.key && !known.has(x.key)) e(x).cut(x.el);
      return;
    }
    if (c.a !== null) {
      if (had === undefined || (had.text !== c.a.text && had.text !== c.b.text && !this.#m.clash(act, null))) return;
      this.#rewrite(had, c.b);
      return;
    }
    if (there !== undefined) return;
    const parent = c.b.answers === null ? undefined : all.theirs.find((x) => x.key === c.b?.answers);
    const above = find(parent ?? null);
    const xml = this.#written(c.b, shape, undefined);
    if (c.b.kind === "new" && c.b.answers !== null) {
      // The one it answers came over with its answers in it, or now took it out.
      if (above === undefined) {
        if (parent !== undefined && all.base.some((x) => x.key === parent.key)) this.#m.lost(act);
        return;
      }
      const t = this.#m.now.tokens(above.part);
      const list = childNamed(t, above.el, "replyLst");
      if (list !== undefined) e(above).append(list, xml);
      else e(above).before(childNamed(t, above.el, "txBody") ?? above.el, `<p188:replyLst>${xml}</p188:replyLst>`);
      return;
    }
    this.#put(c.b, slide, xml);
  }

  /** A comment on a slide that came over whole, whose shapes keep their ids. */
  bring(c: CommentAt, slide: PartName, id: number): void {
    this.#put(c, slide, this.#written(c, (x) => x, undefined).replace(/(<pc:sldMk\b[^>]*?\bsldId=")\d+"/gu, (_, a: string) => `${a}${id}"`));
  }

  /** Theirs' words and state of a comment now has, its answers left as now has them. */
  #rewrite(had: CommentAt, c: CommentAt): void {
    const e = this.#m.edit(had.part);
    if (had.kind !== c.kind) return;
    const [t, tt] = [e.t, this.#m.theirs.tokens(c.part)];
    const name = c.kind === "new" ? "txBody" : "text";
    const [own, theirs] = [childNamed(t, had.el, name), childNamed(tt, c.el, name)];
    if (own !== undefined && theirs !== undefined && had.text !== c.text) e.replace(own, this.#source(tt, theirs));
    if (had.settled !== c.settled) e.attribute(had.el, c.kind === "new" ? "status" : "done", attr(tt, c.el, c.kind === "new" ? "status" : "done") ?? null);
  }

  #put(c: CommentAt, slide: PartName, xml: string): void {
    const own = commentRel(this.#m.now.s, slide, c.kind)?.part;
    if (own != null) {
      const t = this.#m.now.tokens(own);
      this.#m.edit(own).append(t.root, xml);
      return;
    }
    const had = this.#fresh.get(slide);
    if (had !== undefined) {
      had.items.push(xml);
      return;
    }
    const t = this.#m.theirs.tokens(c.part);
    const [root, tag] = [tokenText(t, t.root).replace(/\/>$/u, ">"), /^<([\w:]+)/u.exec(tokenText(t, t.root))?.[1] ?? "p:cmLst"];
    this.#fresh.set(slide, { root, end: `</${tag}>`, items: [xml], name: this.#m.carrier.nameFor(c.part), from: c.part });
  }

  #source(t: XmlTokens, el: number): string {
    const { from, to } = elementRange(t, el);
    return t.source.slice(from, to);
  }

  /** A comment of theirs as now can hold it: its authors by now's ids, and its shapes. */
  #written(c: CommentAt, shape: (id: number) => number, had: CommentAt | undefined): string {
    const t = this.#m.theirs.tokens(c.part);
    const xml = this.#source(t, c.el);
    if (c.kind === "new")
      return xml
        .replace(/\bauthorId="([^"]*)"/gu, (_, id: string) => `authorId="${this.#author("new", id)}"`)
        .replace(/(<ac:spMk\b[^>]*?\bid=")(\d+)"/gu, (_, a: string, id: string) => `${a}${shape(Number(id))}"`);
    const author = this.#author("old", attr(t, c.el, "authorId") ?? "");
    const idx = had === undefined ? this.#next(author) : attr(this.#m.now.tokens(had.part), had.el, "idx");
    return xml.replace(/^(<p:cm\b[^>]*?\bauthorId=")[^"]*"/u, `$1${author}"`).replace(/^(<p:cm\b[^>]*?\bidx=")[^"]*"/u, `$1${idx}"`).replace(/(<p15:parentCm\b[^>]*?\bauthorId=")([^"]*)"/u, (_, a: string, id: string) => `${a}${this.#author("old", id)}"`);
  }

  /** The number of an author's next comment of the old kind, one above all of theirs. */
  #next(author: string): number {
    const part = authorsPart(this.#m.now.s, "old");
    const t = part === null ? null : this.#m.now.tokens(part);
    const el = t === null ? undefined : childElements(t, t.root).find((c) => attr(t, c, "id") === author);
    const n = (this.#lastIdx.get(author) ?? Number(t === null || el === undefined ? 0 : (attr(t, el, "lastIdx") ?? 0))) + 1;
    this.#lastIdx.set(author, n);
    return n;
  }

  /** What now calls an author of theirs, who is listed there from now on. */
  #author(kind: CommentAt["kind"], id: string): string {
    const key = `${kind} ${id}`;
    const had = this.#authors.get(key);
    if (had !== undefined) return had;
    const [own, theirs] = [authorsPart(this.#m.now.s, kind), authorsPart(this.#m.theirs.s, kind)];
    if (theirs === null) return id;
    const tt = this.#m.theirs.tokens(theirs);
    const el = childElements(tt, tt.root).find((c) => attr(tt, c, "id") === id);
    if (el === undefined) return id;
    const t = own === null ? null : this.#m.now.tokens(own);
    const listed = t === null ? [] : childElements(t, t.root).map((c) => ({ id: attr(t, c, "id") ?? "", name: attr(t, c, "name") ?? "" }));
    const same = listed.find((x) => x.name === attr(tt, el, "name"));
    if (same !== undefined) {
      this.#authors.set(key, same.id);
      return same.id;
    }
    const isFree = !listed.some((x) => x.id === id) && ![...this.#authors.values()].includes(id);
    const to = kind === "new" || isFree ? id : String(Math.max(0, ...listed.map((x) => Number(x.id))) + ++this.#ids);
    this.#authors.set(key, to);
    if (kind === "old") this.#lastIdx.set(to, 0);
    this.#freshAuthors.set(kind, [...(this.#freshAuthors.get(kind) ?? []), this.#source(tt, el).replace(/\bid="[^"]*"/u, `id="${to}"`)]);
    return to;
  }

  /** The parts and lists that the comments brought over need. */
  finish(): void {
    const { plan, carrier } = this.#m;
    for (const [slide, f] of this.#fresh) {
      plan.add(f.name, `${XML_DECLARATION}${f.root}${f.items.join("")}${f.end}`, carrier.typeOf(f.from));
      const type = relationshipsOf(this.#m.theirs.s.doc, this.#slideOf(f.from)).find((r) => r.part === f.from)?.type;
      if (type !== undefined) plan.relate(slide, type, { part: f.name });
    }
    for (const [kind, items] of this.#freshAuthors) {
      const [own, theirs] = [authorsPart(this.#m.now.s, kind as CommentAt["kind"]), authorsPart(this.#m.theirs.s, kind as CommentAt["kind"])];
      if (own !== null) this.#m.edit(own).append(this.#m.now.tokens(own).root, items.join(""));
      else if (theirs !== null) {
        const t = this.#m.theirs.tokens(theirs);
        const root = tokenText(t, t.root).replace(/\/>$/u, ">");
        const name = carrier.nameFor(theirs);
        plan.add(name, `${XML_DECLARATION}${root}${items.join("")}</${/^<([\w:]+)/u.exec(root)?.[1] ?? "p:cmAuthorLst"}>`, carrier.typeOf(theirs));
        const type = relationshipsOf(this.#m.theirs.s.doc, this.#m.theirs.s.deck.part).find((r) => r.part === theirs)?.type;
        if (type !== undefined) plan.relate(this.#m.now.s.deck.part, type, { part: name });
      }
    }
    const part = authorsPart(this.#m.now.s, "old");
    if (part === null) return;
    const t = this.#m.now.tokens(part);
    for (const el of childElements(t, t.root)) {
      const last = this.#lastIdx.get(attr(t, el, "id") ?? "");
      if (last !== undefined) this.#m.edit(part).attribute(el, "lastIdx", String(last));
    }
  }

  #slideOf(comments: PartName): PartName {
    return this.#m.theirs.s.deck.slides.find((s) => relationshipsOf(this.#m.theirs.s.doc, s.part).some((r) => r.part === comments))?.part ?? comments;
  }
}
