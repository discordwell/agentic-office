// Markup of `theirs` on its way into `now`: the pictures, charts and addresses it names come with it, its styles are
// those of `now` with the same name, or come too, its lists go on those of `now` its neighbours are in, and every id
// that may stand once in a file is one `now` does not have.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { hash, idsAt } from "../join/ids.ts";
import { elementText, Filling, leadsTo, namedXml, Root } from "../join/parts.ts";
import {
  mainDocumentPart,
  packagePart,
  partBytes,
  partStamp,
  relationshipsOf,
  replaceParts,
  XML_DECLARATION,
  type PartEdit,
  type Relationship,
} from "../opc/index.ts";
import { definitionEdits, type Definition } from "../styles/define.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { tagsRound } from "../revisions/write/index.ts";
import { attr, child, children, namedPart, NOTE_PARTS, readDocument, related, settingsWithNotes, wVal, type Named, type WDoc } from "../wml/index.ts";
import { attributesOf, decodeAttribute, elementRange, escapeAttribute, localName, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";

/** What of `theirs` is something of `now`'s under another id; null for what `now` does not have. */
export interface Same {
  readonly list: (numId: number) => number | null;
  /** A note by its w:id; one that `now` lacks is brought. */
  readonly note: (kind: "footnote" | "endnote", id: string) => string | null;
  /** The comment that a mark of `theirs` is of, by its id in the file; null: the mark stays behind. */
  readonly comment: (id: string) => string | null;
  /** The part of `now` that a page head of `theirs` is; null for one that is new. */
  readonly head: (part: PartName) => PartName | null;
}

const DROPPED: ReadonlySet<string> = new Set(["w:proofErr", "w:lastRenderedPageBreak"]);
const STYLES: ReadonlySet<string> = new Set(["w:pStyle", "w:rStyle", "w:tblStyle", "w:basedOn", "w:next", "w:link"]);

export class Carrying {
  readonly #now: OpenDocument;
  readonly #theirs: OpenDocument;
  readonly #same: Same;
  readonly #fill: Filling;
  readonly #sheets: { readonly now: WDoc; readonly theirs: WDoc };
  #last: number | null = null;
  #ownParas: Set<string> | null = null;
  #ownMarks: Set<string> | null = null;
  readonly #ids = new Map<string, string>();
  readonly #rels = new Map<string, string>();
  readonly #parts = new Map<PartName, PartName>();
  readonly #styles = new Map<string, string>();
  readonly #made: Definition[] = [];
  readonly #lists = new Map<number, number>();
  readonly #roots = new Map<PartName, Root>();
  readonly #notes: { readonly kind: "footnote" | "endnote"; readonly xml: string }[] = [];

  constructor(now: OpenDocument, theirs: OpenDocument, same: Same) {
    this.#now = now;
    this.#theirs = theirs;
    this.#same = same;
    this.#fill = new Filling(now);
    this.#sheets = { now: readDocument(now), theirs: readDocument(theirs) };
  }

  #named(what: RegExp): Set<string> {
    return new Set(this.#sheets.now.stories.flatMap((s) => [...s.named.t.source.matchAll(what)].map((m) => m[1] ?? "")));
  }
  /** Word's paragraph ids and the bookmarks that `now` has. */
  get #paras(): Set<string> {
    return (this.#ownParas ??= new Set([...this.#named(/\sw14:paraId="([^"]+)"/gu)].map((id) => id.toUpperCase())));
  }
  get #marks(): Set<string> {
    return (this.#ownMarks ??= this.#named(/<w:bookmarkStart\b[^>]*\sw:name="([^"]*)"/gu));
  }

  next(): number {
    this.#last = (this.#last ?? maxPackageId(this.#now)) + 1;
    return this.#last;
  }

  /** The element `el` of a part of `theirs`, as a part of `now` holds it. `into`: that part. */
  element(n: Named, from: PartName, el: number, into: PartName): string {
    const range = elementRange(n.t, el);
    const own = this.#splices(n, from, el, n.t.pair[el] ?? el, into);
    const splices = own.map((s) => ({ ...s, from: s.from - range.from, to: s.to - range.from }));
    const xml = this.#declared(n, into, spliceXml(n.t.source.slice(range.from, range.to), splices));
    // The marks that a control's tags are new or struck stand on both sides of each.
    const marks = n.name[el] === "w:sdt" ? tagsRound(n, el) : [];
    const beside = (before: boolean): string => marks.filter((m) => m < el === before).map((m) => this.element(n, from, m, into)).join("");
    return marks.length === 0 ? xml : `${beside(true)}${xml}${beside(false)}`;
  }

  /** A stretch of markup of `theirs` that has no more than tags and properties, as a run's or a link's opening. */
  loose(xml: string, from: PartName, into: PartName): string {
    const n = /<(?!\/?w:)[^\/]|\s(?!w:)[\w.-]+:\w+=/u.test(xml) ? namedPart(this.#theirs, from) : null;
    const own = xml.replace(/(<w:(?:\w+PrChange|ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge)\b[^>]*?\sw:id=")[^"]*"/gu, (_, open: string) => `${open}${String(this.next())}"`);
    return this.#led(n === null ? own : this.#declared(n, into, own), from, into);
  }
  #led(xml: string, from: PartName, into: PartName): string {
    if (!/\s(?:r:|w:(?:val|id|anchor)=)/u.test(xml)) return xml;
    return xml
      .replace(/(\sr:\w+=)"([^"]*)"/gu, (_, a: string, id: string) => `${a}"${escapeAttribute(this.#rel(from, id, into))}"`)
      .replace(/<w:(pStyle|rStyle|tblStyle)(\s+w:val=)"([^"]*)"/gu, (_, el: string, a: string, id: string) => `<w:${el}${a}"${escapeAttribute(this.style(id))}"`)
      .replace(/<w:numId(\s+w:val=)"(\d+)"/gu, (_, a: string, id: string) => `<w:numId${a}"${String(this.list(Number(id)))}"`);
  }

  /**
   * These paragraphs of `now` go, and others of `theirs` come in their place: these keep the ids and the names that stood
   * there. `bookmarks`: by its number in `theirs`, the number in `now` of a bookmark that both have.
   */
  instead(n: Named, paras: readonly number[], bookmarks: ReadonlyMap<string, string>): void {
    this.#ownControls ??= this.#named(/<w:id\s+w:val="([^"]*)"/gu);
    for (const p of paras)
      for (let i = p; i <= (n.t.pair[p] ?? p); i++) {
        const name = n.name[i];
        if (name === "w:p") this.#paras.delete((attr(n, i, "w14", "paraId") ?? "").toUpperCase());
        else if (name === "w:bookmarkStart") this.#marks.delete(attr(n, i, "w", "name") ?? "");
        else if (name === "w:id") this.#ownControls.delete(wVal(n, i) ?? "");
      }
    for (const [theirs, now] of bookmarks) this.#ids.set(`mark|${theirs}`, now);
  }

  /** A bookmark of `now` goes to a new line with its words: that has it by the number it has in `now`. */
  hands(name: string, theirs: string, now: string): void {
    this.#marks.delete(name);
    this.#ids.set(`mark|${theirs}`, now);
  }

  /** Whether `now` lacks a bookmark of this name, which it has from here on. */
  takesBookmark(name: string): boolean {
    if (this.#marks.has(name)) return false;
    this.#marks.add(name);
    return true;
  }

  readonly #opened = new Set<string>();
  /** The id of a paragraph or a row that is brought: `theirs` can have one on several, as an editor leaves it that copies a paragraph at Enter. */
  #own(id: string): string {
    const first = this.#id("para", id, () => this.#para(id));
    const own = this.#opened.has(first) ? this.#para(first) : first;
    this.#opened.add(own);
    return own;
  }
  /** A new paragraph's start tag: its id is its own, where `now` has none of it. */
  opening(open: string): string {
    const id = /\sw14:paraId="([^"]+)"/u.exec(open)?.[1];
    const w14 = this.#sheets.now.stories.find((s) => s.scope === "body")?.named.t.source.includes(" xmlns:w14=") === true;
    return id === undefined || !w14 ? "<w:p>" : `<w:p w14:paraId="${this.#own(id)}">`;
  }

  /** One element that a run or a paragraph of `theirs` holds, given as its markup. */
  piece(xml: string, n: Named, from: PartName, into: PartName): string {
    if (!/\s(?:r:|w:id=|id=|w:val=|w14:paraId=)/u.test(xml) && !/<(?!\/?w:)/u.test(xml)) return xml;
    const root = n.t.source.slice(n.t.start[n.t.root] ?? 0, n.t.start[(n.t.root ?? 0) + 1] ?? 0);
    const alone = read(xml, root);
    const el = children(alone, alone.t.root)[0];
    return el === undefined ? xml : this.element(alone, from, el, into);
  }

  /** The style of `now` that a style of `theirs` is, by its name; one that `now` lacks comes with what it stands on. */
  style(id: string): string {
    const had = this.#styles.get(id);
    if (had !== undefined) return had;
    const [mine, own] = [this.#sheets.now.sheet.byId, this.#sheets.theirs.sheet.byId.get(id)];
    if (own === undefined) return id;
    const name = (own.name ?? id).toLowerCase();
    // Two can have one name but for its capitals: then it is the one with its id.
    const alike = [...mine.values()].filter((s) => s.type === own.type && (s.name ?? s.id).toLowerCase() === name);
    const same = alike.find((s) => s.id === id) ?? alike[0];
    let to = same?.id ?? id;
    if (same === undefined) for (let k = 1; mine.has(to); k++) to = `${id}${String(k)}`;
    this.#styles.set(id, to);
    if (same === undefined) this.#bringStyle(id, to);
    return to;
  }

  #bringStyle(id: string, to: string): void {
    const part = related(relationshipsOf(this.#theirs, mainDocumentPart(this.#theirs)), "styles");
    const n = namedPart(this.#theirs, part);
    if (n === null) return;
    const el = children(n, n.t.root).find((c) => n.name[c] === "w:style" && attr(n, c, "w", "styleId") === id);
    if (el === undefined) return;
    const mine = related(relationshipsOf(this.#now, mainDocumentPart(this.#now)), "styles");
    const own = this.element(n, part as PartName, el, mine ?? mainDocumentPart(this.#now));
    // A file with no styles gets a part that binds no more than Word's first namespace.
    const xml = mine === null ? own.replace(/\s(?!w:|xmlns:w=)[\w-]+:[\w-]+="[^"]*"/gu, "").replace(/<(?!\/?w:)([\w-]+:[\w-]+)\b[^>]*(?:\/>|>.*?<\/\1>)/gsu, "") : own;
    this.#made.push({ k: "style", id: to, xml: xml.replace(/(\sw:styleId=)"[^"]*"/u, `$1"${escapeAttribute(to)}"`).replace(/\sw:default="[^"]*"/u, "") });
  }

  /** The list of `now` that one of `theirs` is; one that it lacks comes with its definition. */
  list(numId: number): number {
    const had = this.#lists.get(numId) ?? this.#same.list(numId);
    if (had !== null && had !== undefined) return had;
    if (numId === 0 || !this.#sheets.theirs.numbering.nums.has(numId)) return numId;
    const part = related(relationshipsOf(this.#theirs, mainDocumentPart(this.#theirs)), "numbering");
    const n = namedPart(this.#theirs, part);
    const nums = [...this.#sheets.now.numbering.nums.keys(), ...this.#lists.values()];
    const to = Math.max(0, ...nums) + 1;
    this.#lists.set(numId, to);
    if (n === null) return to;
    const kids = children(n, n.t.root);
    const num = kids.find((c) => n.name[c] === "w:num" && attr(n, c, "w", "numId") === String(numId));
    const abstract = num === undefined ? undefined : wVal(n, child(n, num, "w:abstractNumId"));
    const def = kids.find((c) => n.name[c] === "w:abstractNum" && attr(n, c, "w", "abstractNumId") === abstract);
    if (num === undefined || def === undefined) return to;
    this.#abstracts.push({ to, num: elementText(n, num), def: elementText(n, def).replace(/<w:(?:nsid|tmpl|styleLink|numStyleLink)\b[^>]*\/>/gu, "") });
    return to;
  }
  readonly #abstracts: { readonly to: number; readonly num: string; readonly def: string }[] = [];

  #id(kind: string, id: string, fresh: () => string): string {
    const key = `${kind}|${id}`;
    const had = this.#ids.get(key);
    if (had !== undefined) return had;
    const made = fresh();
    this.#ids.set(key, made);
    return made;
  }

  /** The splices that make tokens [from, to] of a part of `theirs` mean the same in `now`. */
  #splices(n: Named, part: PartName, from: number, to: number, into: PartName): XmlSplice[] {
    const out: XmlSplice[] = [];
    const { t } = n;
    /** Bookmarks that `now` has already, by their number: both their marks stay behind. */
    const known = new Set<string>();
    for (let i = from; i <= to; i++) {
      const name = n.name[i] ?? "";
      if (name === "") continue;
      const gone = (): void => {
        out.push({ ...elementRange(t, i), text: "" });
        if (t.kind[i] === TOKEN.start) i = t.pair[i] ?? i;
      };
      if (DROPPED.has(name)) {
        gone();
        continue;
      }
      if (name === "w:bookmarkStart" || name === "w:bookmarkEnd") {
        const id = attr(n, i, "w", "id") ?? "";
        if (name === "w:bookmarkStart" && this.#marks.has(attr(n, i, "w", "name") ?? "")) known.add(id);
        if (known.has(id)) {
          gone();
          continue;
        }
      }
      if (/^w:comment(?:RangeStart|RangeEnd|Reference)$/u.test(name)) {
        const now = this.#same.comment(attr(n, i, "w", "id") ?? "");
        if (now === null) gone();
        else out.push(...value(n, i, "id", now));
        continue;
      }
      if (name === "w:footnoteReference" || name === "w:endnoteReference") {
        const kind = name === "w:footnoteReference" ? "footnote" : "endnote";
        out.push(...value(n, i, "id", this.#note(kind, attr(n, i, "w", "id") ?? "")));
        continue;
      }
      if (STYLES.has(name)) {
        const id = wVal(n, i);
        if (id !== undefined) out.push(...value(n, i, "val", this.style(id)));
        continue;
      }
      if (name === "w:numId") {
        const id = Number(wVal(n, i) ?? 0);
        out.push(...value(n, i, "val", String(this.list(id))));
        continue;
      }
      for (const a of attributesOf(t, i)) {
        const colon = a.name.indexOf(":");
        if (colon < 0 || n.scope[i]?.get(a.name.slice(0, colon)) !== "r" || a.raw === "") continue;
        out.push({ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(this.#rel(part, decodeAttribute(a.raw), into)) });
      }
      for (const x of idsAt(n, i)) {
        const now =
          x.kind === "para"
            ? this.#own(x.value)
            : x.kind === "control"
              ? this.#id("control", x.value, () => this.#control(x.value))
            : x.kind === "move"
              ? this.#id("move", x.value, () => this.#move(x.value))
            : ["mark", "drawing", "textbox"].includes(x.kind)
              ? this.#id(x.kind, x.value, () => String(this.next()))
              : x.kind === "bookmark" && name === "w:bookmarkStart"
                ? (this.#marks.add(x.value), x.value)
                : x.value;
        if (now !== x.value) out.push({ from: x.from, to: x.to, text: escapeAttribute(now) });
      }
    }
    return out;
  }

  #ownMoves: Set<string> | null = null;
  /** The name that ties the two places of a move together: another one where `now` has a move of it. */
  #move(name: string): string {
    this.#ownMoves ??= this.#named(/<w:move(?:From|To)RangeStart\b[^>]*\sw:name="([^"]*)"/gu);
    let to = name;
    for (let k = 1; this.#ownMoves.has(to); k++) to = `move${String(k)}`;
    this.#ownMoves.add(to);
    return to;
  }
  #ownControls: Set<string> | null = null;
  /** A control's number, which is its field's name: its own where `now` has none of it. */
  #control(id: string): string {
    this.#ownControls ??= this.#named(/<w:id\s+w:val="([^"]*)"/gu);
    let to = id;
    for (let k = 1; this.#ownControls.has(to); k++) to = String((hash(`${id}/${String(k)}`) % 0x7ffffffe) + 1);
    this.#ownControls.add(to);
    return to;
  }

  /** The paragraph keeps its id where `now` has none of it, so that a program that shows `theirs` finds it again. */
  #para(id: string): string {
    let to = id.toUpperCase();
    for (let k = 1; this.#paras.has(to); k++) to = ((hash(`${id}/${String(k)}`) % 0x7ffffffe) + 1).toString(16).toUpperCase().padStart(8, "0");
    this.#paras.add(to);
    return to;
  }

  /** A comment's mark of `theirs` as `now` holds it; null for one of a comment that is not brought. */
  mark(xml: string): string | null {
    const id = /\sw:id="([^"]*)"/u.exec(xml)?.[1];
    const now = id === undefined ? null : this.#same.comment(id);
    return now === null ? null : xml.replace(/(\sw:id=)"[^"]*"/u, `$1"${now}"`);
  }

  /** The namespaces that markup of a part of `theirs` needs, on the part of `now` it goes into, or on itself. */
  #declared(n: Named, into: PartName, xml: string): string {
    const root = this.#root(into);
    if (root === null || !root.lacks(n, xml)) return xml;
    const more = root.admit(n);
    return more === "" ? xml : xml.replace(/^<[^\s/>]+/u, (tag) => tag + more);
  }
  #root(part: PartName): Root | null {
    const had = this.#roots.get(part);
    if (had !== undefined) return had;
    const n = namedPart(this.#now, part);
    if (n === null) return null;
    const root = new Root(n);
    this.#roots.set(part, root);
    return root;
  }
  /** The splices of a part's root tag that what was brought into it asks for. */
  rootSplices(part: PartName): XmlSplice[] {
    return this.#roots.get(part)?.splices().filter((s) => s.text !== "" || s.from !== s.to) ?? [];
  }

  /** A relationship of a part of `theirs`, by its id, as one of a part of `now`. */
  #rel(from: PartName, id: string, into: PartName): string {
    const key = `${from}|${id}|${into}`;
    const had = this.#rels.get(key);
    if (had !== undefined) return had;
    const r = relationshipsOf(this.#theirs, from).find((x) => x.id === id);
    if (r === undefined) return id;
    const to = this.#there(r, into)?.id ?? this.#fill.link(into, leadsTo(r, r.part === null || r.external ? null : this.#part(r.part)));
    this.#rels.set(key, to);
    return to;
  }
  /** The relationship `now`'s part has already to the same thing. */
  #there(r: Relationship, into: PartName): Relationship | undefined {
    if (r.part !== null && /\/(?:header|footer)$/u.test(r.type)) {
      const head = this.#same.head(r.part);
      return head === null ? undefined : relationshipsOf(this.#now, into).find((x) => x.type === r.type && x.part === head);
    }
    const stamp = r.part === null ? null : partStamp(this.#theirs, r.part);
    const alike = relationshipsOf(this.#now, into).filter((x) =>
      x.type !== r.type ? false : r.external ? x.external && x.target === r.target : x.part !== null && stamp !== null && partStamp(this.#now, x.part) === stamp,
    );
    return alike.find((x) => x.id === r.id) ?? alike[0];
  }

  /** A part of `theirs` in `now`, with all that it leads to. */
  #part(was: PartName): PartName {
    const had = this.#parts.get(was);
    if (had !== undefined) return had;
    const read = partBytes(this.#theirs, was);
    const type = packagePart(this.#theirs, was)?.contentType ?? null;
    const bytes = read?.ok === true ? read.bytes : new Uint8Array();
    const rels = relationshipsOf(this.#theirs, was);
    if (rels.length === 0 && packagePart(this.#theirs, was)?.xml == null) {
      const now = this.#fill.once(was, bytes, type);
      this.#parts.set(was, now);
      return now;
    }
    const now = this.#fill.name(was);
    this.#parts.set(was, now);
    this.#fill.put({ part: now, bytes }, type);
    for (const r of rels) this.#fill.link(now, leadsTo(r, r.part === null || r.external ? null : this.#part(r.part)), r.id);
    return now;
  }

  #note(kind: "footnote" | "endnote", id: string): string {
    return this.#id(kind, id, () => {
      const had = this.#same.note(kind, id);
      if (had !== null) return had;
      const story = this.#sheets.theirs.stories.find((s) => s.scope === (kind === "footnote" ? "fn" : "en"));
      const mine = this.#sheets.now.stories.find((s) => s.scope === story?.scope);
      const n = story?.named;
      const el = n === undefined ? undefined : children(n, n.t.root).find((c) => n.name[c] === `w:${kind}` && attr(n, c, "w", "id") === id);
      if (story === undefined || n === undefined || el === undefined) return id;
      const to = String(this.next());
      this.#notes.push({ kind, xml: this.element(n, story.part, el, mine?.part ?? this.#newPart(`${kind}s`)).replace(/(\sw:id=)"[^"]*"/u, `$1"${to}"`) });
      return to;
    });
  }

  /** `now` with the parts that hold what was brought, and `edits`, by part, spliced in. */
  finish(edits: ReadonlyMap<PartName, readonly XmlSplice[]>): OpenDocument | string {
    const splices = new Map<PartName, XmlSplice[]>([...edits].map(([part, some]) => [part, [...some]] as const));
    const at = (part: PartName): XmlSplice[] => {
      const had = splices.get(part) ?? [];
      splices.set(part, had);
      return had;
    };
    for (const kind of ["footnote", "endnote"] as const) this.#noteParts(kind, at);
    for (const { kind, xml } of this.#notes) {
      const mine = this.#sheets.now.stories.find((s) => s.scope === (kind === "footnote" ? "fn" : "en"));
      if (mine === undefined) continue;
      const { t } = mine.named;
      const end = t.start[t.pair[t.root] ?? t.root] ?? 0;
      at(mine.part).push({ from: end, to: end, text: xml });
    }
    for (const part of this.#roots.keys()) at(part).push(...this.rootSplices(part));
    const texts = new Map<PartName, string>();
    for (const [part, some] of splices) {
      const n = some.length === 0 ? null : namedPart(this.#now, part);
      if (n !== null) texts.set(part, spliceXml(n.t.source, joined(some)));
    }
    this.#namedControls(texts);
    for (const [part, text] of texts) texts.set(part, withoutDecided(namedPart(this.#now, part)?.t.source ?? "", text));
    for (const [part, text] of texts) this.#fill.put({ part, text }, null);
    this.#newLists();
    const filled = this.#fill.finish();
    if (!filled.ok) return filled.refusal.detail;
    const styled = definitionEdits(filled.doc, this.#made);
    if (!styled.ok) return styled.id;
    const done = replaceParts(filled.doc, [...styled.edits]);
    if (!done.ok) return done.refusal.detail;
    const lists = this.#listEdit(done.doc);
    if (lists === null) return done.doc;
    const last = replaceParts(done.doc, [lists]);
    return last.ok ? last.doc : last.refusal.detail;
  }

  /** A control that came has the id it had, by which a program finds its field, where none of the file has it any more. */
  #namedControls(texts: Map<PartName, string>): void {
    const came = [...this.#ids].flatMap(([key, now]) => (key.startsWith("control|") && key !== `control|${now}` ? [[key.slice("control|".length), now] as const] : []));
    if (came.length === 0) return;
    const all = this.#sheets.now.stories.map((s) => texts.get(s.part) ?? s.named.t.source);
    const has = new Set(all.flatMap((text) => [...text.matchAll(CONTROL_ID)].map((m) => m[2])));
    const back = new Map(came.flatMap(([id, now]) => (has.has(id) ? [] : [[now, id] as const])));
    if (back.size > 0) for (const [part, text] of texts) texts.set(part, text.replace(CONTROL_ID, (whole, open: string, id: string) => (back.has(id) ? `${open}"${back.get(id) ?? id}"` : whole)));
  }

  /** A part that `now` lacks, by its kind, which is the end of its name and of its types. */
  #newPart(kind: string): PartName {
    const had = this.#newParts.get(kind);
    if (had !== undefined) return had;
    const main = mainDocumentPart(this.#now);
    const part = this.#fill.name(`${main.slice(0, main.lastIndexOf("/") + 1)}${kind}.xml` as PartName);
    this.#newParts.set(kind, part);
    return part;
  }
  readonly #newParts = new Map<string, PartName>();
  #putNew(kind: string, text: string): void {
    const part = this.#newPart(kind);
    this.#fill.put({ part, text: `${XML_DECLARATION}${text}` }, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
    this.#fill.link(mainDocumentPart(this.#now), { type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`, part });
  }
  /** The notes brought into a file that has none: with the lines that `theirs` draws above its notes. */
  #noteParts(kind: "footnote" | "endnote", at: (part: PartName) => XmlSplice[]): void {
    const notes = this.#notes.filter((x) => x.kind === kind);
    const scope = kind === "footnote" ? "fn" : "en";
    const n = this.#sheets.theirs.stories.find((s) => s.scope === scope)?.named;
    if (notes.length === 0 || n === undefined || this.#sheets.now.stories.some((s) => s.scope === scope)) return;
    const lines = children(n, n.t.root).filter((c) => n.name[c] === `w:${kind}` && (attr(n, c, "w", "type") ?? "normal") !== "normal");
    const open = n.t.source.slice(n.t.start[n.t.root], n.t.start[n.t.root + 1]);
    this.#putNew(`${kind}s`, `${open}${lines.map((c) => elementText(n, c)).join("")}${notes.map((x) => x.xml).join("")}</w:${kind}s>`);
    const settings = related(relationshipsOf(this.#now, mainDocumentPart(this.#now)), "settings");
    const s = namedPart(this.#now, settings);
    const text = s === null ? null : settingsWithNotes(s, [NOTE_PARTS[scope]]);
    if (s !== null && settings !== null && text !== null) at(settings).push({ from: 0, to: s.t.source.length, text });
  }
  /** The lists brought into a file that has none. */
  #newLists(): void {
    const part = related(relationshipsOf(this.#now, mainDocumentPart(this.#now)), "numbering");
    if (this.#abstracts.length === 0 || part !== null) return;
    const theirs = related(relationshipsOf(this.#theirs, mainDocumentPart(this.#theirs)), "numbering");
    const n = namedPart(this.#theirs, theirs);
    if (n === null) return;
    const { defs, nums } = this.#listXml(-1);
    this.#putNew("numbering", `${n.t.source.slice(n.t.start[n.t.root], n.t.start[n.t.root + 1])}${defs}${nums}</w:numbering>`);
    this.#abstracts.length = 0;
  }
  #listXml(top: number): { readonly defs: string; readonly nums: string } {
    let id = top;
    const [defs, nums]: [string[], string[]] = [[], []];
    for (const a of this.#abstracts) {
      const def = String(++id);
      defs.push(a.def.replace(/(\sw:abstractNumId=)"[^"]*"/u, `$1"${def}"`));
      nums.push(a.num.replace(/(\sw:numId=)"[^"]*"/u, `$1"${String(a.to)}"`).replace(/(<w:abstractNumId\s+w:val=)"[^"]*"/u, `$1"${def}"`));
    }
    return { defs: defs.join(""), nums: nums.join("") };
  }

  #listEdit(doc: OpenDocument): PartEdit | null {
    const part = related(relationshipsOf(doc, mainDocumentPart(doc)), "numbering");
    const n = namedPart(doc, part);
    if (this.#abstracts.length === 0 || n === null || part === null) return null;
    const { t } = n;
    const kids = children(n, t.root);
    const tops = kids.flatMap((c) => (n.name[c] === "w:abstractNum" ? [Number(attr(n, c, "w", "abstractNumId") ?? 0)] : []));
    const { defs, nums } = this.#listXml(Math.max(-1, ...tops));
    const end = t.start[t.pair[t.root] ?? t.root] ?? 0;
    const first = kids.find((c) => n.name[c] === "w:num");
    const last = kids.find((c) => n.name[c] === "w:numIdMacAtCleanup");
    const before = first === undefined ? (last === undefined ? end : (t.start[last] ?? end)) : (t.start[first] ?? end);
    const after = last === undefined ? end : (t.start[last] ?? end);
    const theirs = namedPart(this.#theirs, related(relationshipsOf(this.#theirs, mainDocumentPart(this.#theirs)), "numbering"));
    const root = new Root(n);
    const more = theirs === null ? "" : root.admit(theirs);
    const bound = (xml: string): string => (more === "" ? xml : xml.replace(/<w:(?:abstractNum|num)(?=[\s>])/gu, (tag) => tag + more));
    return { part, text: spliceXml(t.source, joined([...root.splices().filter((s) => s.text !== "" || s.from !== s.to), { from: before, to: before, text: bound(defs) }, { from: after, to: after, text: bound(nums) }])) };
  }
}

/** The marks of moves in a part that hold nothing any more that waits, by the number of each. */
function emptyMoves(text: string): Set<string> {
  const out = new Set<string>();
  for (const m of text.matchAll(/<w:(moveFrom|moveTo)RangeStart\b[^>]*\sw:id="([^"]*)"[^>]*>/gu)) {
    const [, kind = "", id = ""] = m;
    const end = text.slice(m.index).search(new RegExp(`<w:${kind}RangeEnd\\b[^>]*\\sw:id="${id}"`, "u"));
    const open = Math.max(text.lastIndexOf("<w:p>", m.index), text.lastIndexOf("<w:p ", m.index));
    const from = open < 0 || text.slice(open, m.index).includes("</w:p>") ? m.index : open;
    if (end >= 0 && !new RegExp(`<w:${kind}[\\s>]`, "u").test(text.slice(from, m.index + end))) out.add(`${kind} ${id}`);
  }
  return out;
}
/** A part without the marks of the moves that were decided on the way from `was`. */
function withoutDecided(was: string, text: string): string {
  if (!was.includes("RangeStart")) return text;
  const before = emptyMoves(was);
  const gone = [...emptyMoves(text)].filter((x) => !before.has(x));
  return gone.length === 0 ? text : text.replace(/<w:(moveFrom|moveTo)Range(?:Start|End)\b[^>]*\sw:id="([^"]*)"[^>]*>/gu, (whole, kind: string, id: string) => (gone.includes(`${kind} ${id}`) ? "" : whole));
}

const CONTROL_ID = /(<w:id\s+w:val=)"([^"]*)"/gu;

/** Splices in order, those at one place in the order they were asked for made one. */
function joined(splices: readonly XmlSplice[]): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (const s of [...splices].map((x, k) => ({ x, k })).sort((a, b) => a.x.from - b.x.from || a.x.to - b.x.to || a.k - b.k).map(({ x }) => x)) {
    const last = out.at(-1);
    if (last !== undefined && last.from === s.from && last.to === last.from) out[out.length - 1] = { from: s.from, to: s.to, text: last.text + s.text };
    else out.push(s);
  }
  return out;
}

function value(n: Named, el: number, local: string, text: string): XmlSplice[] {
  const a = attributesOf(n.t, el).find((x) => localName(x.name) === local);
  return a === undefined || a.raw === escapeAttribute(text) ? [] : [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(text) }];
}

/** Markup made here, named, for a reader that takes a part's. */
export const read = (xml: string, root: string): Named => namedXml(`${root}${xml}</${/^<([^\s>]+)/u.exec(root)?.[1] ?? "x"}>`);
