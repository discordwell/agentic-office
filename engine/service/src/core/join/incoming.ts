// One file on its way into the joined one: its body, and every part its body reaches, with the names, ids, styles,
// lists and fields that would mean something else there as they must be to mean and look the same.
import type { PartName } from "@agentic-office/types";
import { packagePart, partBytes, relationshipsOf } from "../opc/index.ts";
import { CUSTOM_XML_REL, sectionProps, type Named } from "../wml/index.ts";
import { child, children, nameElements } from "../wml/names.ts";
import { markupAt } from "../constructs/xml.ts";
import { fieldSplices, type FieldNames } from "./fields.ts";
import { LISTED, type FileRead, type Listed } from "./file.ts";
import { wordsAtIndent } from "./edge.ts";
import type { Renamed } from "./ids.ts";
import { separates, type Joining } from "./joining.ts";
import { boundData, relationSplices, unboundSplices } from "./links.ts";
import { FileLists } from "./lists.ts";
import { noteItems, passesEndnotes } from "./notes.ts";
import { Paragraphs, sectionOn } from "./paragraphs.ts";
import { leadsTo, withAttributes } from "./parts.ts";
import { pagesCode, plainSection, sectionOnly, sectionSplices } from "./sections.ts";
import { Source, type Item } from "./source.ts";
import { FileStyles } from "./styles.ts";
import { Rethemed, themeOf } from "./theme.ts";

type Rel = (id: string) => string;
const SAME: Rel = (id) => id;
const NONE: ReadonlyMap<number, string> = new Map();
/** The marks of a range between two blocks, which are no block themselves. */
const MARK = /^w:(?:bookmark|commentRange|moveFromRange|moveToRange|perm)(?:Start|End)$/u;

export class Incoming {
  private readonly j: Joining;
  private readonly f: FileRead;
  /** It is the first: its styles, lists and ids are the joined file's. */
  private readonly leads: boolean;
  private readonly renamed: Renamed;
  private readonly theme: Rethemed;
  private readonly lists: FileLists;
  private readonly styles: FileStyles;
  /** Its tables' place is counted otherwise than in the joined file (edge.ts): 1 where from their words, -1 from their edge. */
  private readonly moved: 1 | -1 | null;
  /** The joined file's part for each of its own that came. */
  private readonly parts = new Map<PartName, PartName>();
  private readonly rels = new Map<string, string>();
  /** The bookmarks its fields ask for: around it, and on its last page. */
  private readonly marks = new Map<"_JoinedFile" | "_JoinedFileEnd", string>();
  private readonly counts = new Set<string>();

  constructor(j: Joining, f: FileRead, leads: boolean) {
    this.j = j;
    this.f = f;
    this.leads = leads;
    this.renamed = j.ids.take(f.held);
    this.theme = new Rethemed(j.oneLook ? j.theme : themeOf(f.theme, f.settings), j.theme);
    this.lists = new FileLists(f.numbering, this.theme, f.wdoc.sheet, j.listIds);
    this.styles = new FileStyles(j.styles, f.styles, this.theme, this.lists, f.label);
    const words = wordsAtIndent(f.settings);
    this.moved = words === j.wordsAtIndent ? null : words ? 1 : -1;
  }

  /** The file's body after those before it, and all it reaches. `more`: another file follows. The sections it has. */
  bring(more: boolean): number {
    const { f, j } = this;
    const { n } = f;
    const src = new Source(n);
    const rel: Rel = (id) => this.relIn(f.main, j.first.main, id);
    const own = sectionSplices({ n, settings: f.settings, leads: this.leads, evens: j.evens, before: j.leaves, on: f.on, given: j.headsGiven(), blank: (which, low) => j.blank(which, low), rel, items: this.sectionItems() });
    j.leaves = own.leaves;
    src.add(own.splices);
    this.linked(src, rel, rel);
    const kids = children(n, f.body);
    const tail = kids.find((c) => n.name[c] === "w:sectPr") ?? -1;
    const blocks = kids.filter((c) => c !== tail);
    const last = tail < 0 ? plainSection(n, f.body) : src.element(tail);
    const end = lastParagraph(n, blocks);
    const holds = more && end >= 0;
    if (this.leads) src.add(holds ? [sectionOn(n, end, last)] : []);
    else src.add(new Paragraphs(n, this.styles, this.lists, this.moved).splices(holds ? new Map([[end, last]]) : NONE));
    src.add(fieldSplices(n, this.fieldNames()));
    this.bringListed();
    if (this.leads) this.recountHeaders();
    this.place(blocks, end, src, more && !holds ? last : null);
    if (!more) j.last = this.leads ? last : withAttributes(last, j.root.admit(n));
    for (const c of this.counts) j.counted.add(c);
    if (!this.leads) this.finish();
    return Math.max(1, sectionProps(n).length);
  }

  /** What the settings of the joined file would change in the file's sections. */
  private sectionItems(): (sect: number) => readonly Item[] {
    const { f, j } = this;
    const passed = j.endnotes ? passesEndnotes(f.n, f.settings) : null;
    return (sect) => [...(this.leads ? [] : noteItems(f.n, sect, f.settings, j.first.settings)), ...(passed?.has(sect) === true ? [passed.get(sect) as Item] : [])];
  }

  private finish(): void {
    const { f, j } = this;
    if (f.styles !== null) j.stylesPart.root.admit(f.styles);
    if (f.numbering !== null) j.numbering.root.admit(f.numbering);
    for (const part of boundData(f.doc, f.held)) j.fill.link(j.first.main, { type: CUSTOM_XML_REL, part: this.copied(part, SAME) });
    this.styles.finish();
    const from = f.rels.find((r) => r.type.endsWith("/numbering"))?.part ?? null;
    const rel: Rel = (id) => (from === null ? id : this.relIn(from, j.numbering.part, id));
    this.lists.finish(j.lists, (id) => this.styles.own(id), (own) => own.linkPictures((n) => relationSplices(n, rel, SAME)));
  }

  /** The blocks into the body, the bookmarks its fields ask for among them. `apart`: section properties that need a paragraph. */
  private place(blocks: readonly number[], end: number, src: Source, apart: string | null): void {
    const { f, j } = this;
    const m = markupAt(f.n, f.body);
    const at = end < 0 ? blocks.length : blocks.indexOf(end) + 1;
    const pieces = blocks.slice(0, at).map((c) => src.element(c));
    const after = blocks.slice(at).map((c) => src.element(c));
    if (apart !== null) pieces.push(sectionOnly(f.n, f.body, apart));
    const mark = (name: "_JoinedFile" | "_JoinedFileEnd"): [string, string] => {
      const own = this.marks.get(name);
      if (own === undefined) return ["", ""];
      const id = this.j.ids.fresh("mark", "");
      return [m.tag("bookmarkStart", [["w:id", id], ["w:name", own]], true), m.tag("bookmarkEnd", [["w:id", id]], true)];
    };
    const [open, close] = mark("_JoinedFile");
    const closing = `${after.join("")}${mark("_JoinedFileEnd").join("")}${close}`;
    if (closing !== "" && (end >= 0 || apart !== null)) pieces.push(withLast(pieces.pop() ?? "", m.w.el("p"), closing));
    else if (closing !== "") pieces.push(closing);
    if (open !== "") pieces.unshift(open);
    const more = this.leads ? "" : j.root.admit(f.n);
    j.body.push(...pieces.map((p) => withAttributes(p, more)));
  }

  /** The id a relationship of a part whose elements go into another has there; the part it leads to comes along. */
  private relIn(from: PartName, to: PartName, id: string): string {
    const key = `${from} ${id}`;
    const had = this.leads ? id : this.rels.get(key);
    if (had !== undefined) return had;
    const r = relationshipsOf(this.f.doc, from).find((x) => x.id === id);
    if (r === undefined) return id;
    const to_ = r.part === null ? null : this.copied(r.part, (x) => this.relIn(from, to, x));
    const now = this.j.fill.link(to, leadsTo(r, to_));
    this.rels.set(key, now);
    return now;
  }

  /** The joined file's own of a part, brought with all it reaches. `reaching`: the ids of the part that leads to it. */
  private copied(part: PartName, reaching: Rel): PartName {
    const { doc } = this.f;
    const { fill } = this.j;
    const had = this.parts.get(part);
    const held = packagePart(doc, part);
    if (had !== undefined || held === undefined) return had ?? part;
    const links = relationshipsOf(doc, part);
    const read = held.xml === null ? partBytes(doc, part) : null;
    const alone = links.length === 0 && read?.ok === true;
    const now = alone ? fill.once(part, read.bytes, held.contentType) : fill.name(part);
    this.parts.set(part, now);
    if (alone) return now;
    for (const r of links) fill.link(now, leadsTo(r, r.part === null ? null : this.copied(r.part, SAME)), r.id);
    if (held.xml !== null) fill.put({ part: now, text: this.dressed(nameElements(held.xml.tokens), null, reaching).text() }, held.contentType);
    else if (read?.ok === true) fill.put({ part: now, bytes: read.bytes }, held.contentType);
    return now;
  }

  /** A part of the file as it stands in the joined one. `to`: the ids of the part its elements go into, null where it stays a part. */
  private dressed(n: Named, to: Rel | null, reaching: Rel): Source {
    const src = new Source(n);
    this.linked(src, to, reaching);
    if (!this.leads) src.add(new Paragraphs(n, this.styles, this.lists, this.moved).splices(NONE));
    src.add(fieldSplices(n, this.fieldNames()));
    return src;
  }

  private linked(src: Source, to: Rel | null, reaching: Rel): void {
    if (this.leads) return;
    src.add(this.renamed.splices(src.n));
    src.add(this.theme.splices(src.n));
    src.add(relationSplices(src.n, to, reaching));
    src.add(unboundSplices(src.n));
  }

  private fieldNames(): FieldNames {
    const mark = (name: "_JoinedFile" | "_JoinedFileEnd"): string => {
      const own = this.marks.get(name) ?? this.j.ids.fresh("bookmark", name);
      this.marks.set(name, own);
      return own;
    };
    const { properties } = this.f;
    return {
      bookmarks: this.renamed.names("bookmark"),
      gone: this.f.gone,
      styles: this.styles.renamed(),
      whole: () => mark("_JoinedFile"),
      pages: () => (this.f.on.numbers || this.j.through ? null : pagesCode(this.f.n, () => mark("_JoinedFileEnd"))),
      counted: this.j.counted,
      counts: this.counts,
      runsOn: !this.leads && this.f.on.numbers,
      goOn: this.j.goOn,
      keeps: (name) => this.leads || (properties.has(name) && properties.get(name) === this.j.first.properties.get(name)),
    };
  }

  /** The first file's headers and footers, whose fields count its own pages from here on. */
  private recountHeaders(): void {
    const { f, j } = this;
    for (const r of f.rels) {
      const xml = r.part === null || !/\/(?:header|footer)$/u.test(r.type) ? null : (packagePart(f.doc, r.part)?.xml ?? null);
      if (r.part === null || xml === null) continue;
      const text = this.dressed(nameElements(xml.tokens), null, SAME).text();
      if (text !== xml.tokens.source) j.fill.put({ part: r.part, text }, null);
    }
  }

  private bringListed(): void {
    if (this.leads) return;
    for (const kind of LISTED) {
      const own = this.f.listed.get(kind);
      if (own !== undefined) this.bringPart(kind, own.part, own.n);
    }
  }

  /** The file's notes, comments, people or fonts after those of the files before it. */
  private bringPart(kind: Listed, part: PartName, n: Named): void {
    const { f, j } = this;
    const own = children(n, n.t.root).filter((c) => !separates(n, c) && (!(kind === "people" || kind === "fontTable") || j.isNew(kind, n, c)));
    if (own.length === 0) return;
    const rel = f.rels.find((r) => r.part === part)?.type ?? "";
    const to = j.listed(kind, { part, n }, { rel, content: packagePart(f.doc, part)?.contentType ?? null });
    const inTo: Rel = (id) => this.relIn(part, to.name, id);
    const src = this.dressed(n, inTo, inTo);
    const more = to.admit(n);
    to.add(...own.map((c) => withAttributes(src.element(c), more)));
  }
}

/** The body's last paragraph, where nothing but marks follow it and it can take its section's properties; else -1. */
function lastParagraph(n: Named, blocks: readonly number[]): number {
  const end = blocks.findLast((c) => !MARK.test(n.name[c] ?? "")) ?? -1;
  if (end < 0 || n.name[end] !== "w:p") return -1;
  const pPr = child(n, end, "w:pPr");
  const mark = child(n, pPr, "w:rPr");
  // One whose mark is a tracked change goes with an accept or a reject, and its section with it.
  const goes = ["w:ins", "w:del", "w:moveFrom", "w:moveTo"].some((x) => child(n, mark, x) >= 0);
  return goes || child(n, pPr, "w:sectPr") >= 0 ? -1 : end;
}

/** An element `name`'s markup with `xml` last in it. */
function withLast(el: string, name: string, xml: string): string {
  const empty = /\s*\/>$/u.exec(el);
  return empty !== null ? `${el.slice(0, empty.index)}>${xml}</${name}>` : `${el.slice(0, el.lastIndexOf("</"))}${xml}</${name}>`;
}
