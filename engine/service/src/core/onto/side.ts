// One version of a part, as a merge asks for it: the markup of its elements, their looks, and what its objects are.
import type { OpenDocument } from "@agentic-office/contracts";
import { cellLook, pagesLook, paraLook, plainLook, rowLook, runLooks, tableLook, type Look, type LookIn } from "../compare/look.ts";
import { partStamp, relationshipsOf, type Relationship } from "../opc/index.ts";
import { attr, children, type Named, type Story, type WBlock, type WCell, type WDoc, type WPara, type WRow, type WTable } from "../wml/index.ts";
import { decodeText, elementRange } from "../xml/index.ts";
import { controlAt, heldIn, type Control } from "./controls.ts";
import type { Version } from "./paragraph.ts";
import { givenIn, saidTwice } from "./said.ts";

/** One version of a part. */
export class Side {
  readonly at: LookIn;
  readonly n: Named;
  readonly story: Story;
  readonly #paras = new Map<number, WPara>();
  readonly #rows = new Map<number, { readonly row: WRow; readonly table: WTable }>();
  readonly #cells = new Map<number, { readonly cell: WCell; readonly row: WRow; readonly table: WTable }>();
  readonly #tables = new Map<number, WTable>();
  /** A note of the file by its kind and w:id, as all three versions call it. */
  readonly #note: (kind: "fn" | "en", id: string) => string;

  /** A comment of the file by its w:id, as all three versions call it; null for one that the others lack. */
  readonly #comment: (id: string) => string | null;
  /** The same for one that stands on other lines than it did, too. */
  readonly #anywhere: (id: string) => string | null;
  #bookmarks: Map<string, string> | null = null;

  constructor(doc: OpenDocument, wdoc: WDoc, story: Story, note: (kind: "fn" | "en", id: string) => string, comment: (id: string) => string | null, anywhere: (id: string) => string | null = comment) {
    this.at = { doc, wdoc, story };
    this.n = story.named;
    this.story = story;
    this.#note = note;
    this.#comment = comment;
    this.#anywhere = anywhere;
    const walk = (blocks: readonly WBlock[]): void => {
      for (const b of blocks)
        if (b.k === "p") this.#paras.set(b.at, b);
        else if (b.k === "sdt") walk(b.blocks);
        else {
          this.#tables.set(b.at, b);
          for (const row of b.rows) {
            this.#rows.set(row.at, { row, table: b });
            for (const cell of row.cells) {
              this.#cells.set(cell.at, { cell, row, table: b });
              walk(cell.blocks);
            }
          }
        }
    };
    walk(story.blocks);
  }
  source(el: number): string {
    const { from, to } = elementRange(this.n.t, el);
    return this.n.t.source.slice(from, to);
  }
  /** `was`: of a group, by paragraph, the one of `base` that it is. */
  version(el: number, group: readonly number[] = [el], was: ReadonlyMap<number, number> = new Map()): Version {
    const para = this.#paras.get(el);
    const ownOf = (p: number): Look => {
      const of = this.#paras.get(p);
      return of === undefined ? NO_LOOK : paraLook({ ...this.at }, of).own;
    };
    let looks: Map<number, Look> | null = null;
    const { doc, story } = this.at;
    return {
      n: this.n,
      el,
      ...(group.length < 2 ? {} : { group }),
      was,
      part: story.part,
      look: (run) => (looks ??= new Map(group.flatMap((p) => [...(this.#paras.has(p) ? runLooks(this.at, this.#paras.get(p) as WPara) : [])]))).get(run) ?? NO_LOOK,
      own: ownOf(el),
      ownOf,
      twice: (p) => this.twice(p),
      plain: (pStyle, rStyle) => plainLook(this.at.wdoc, pStyle, rStyle, para?.cell),
      shape: shapeOf,
      control: (at) => this.control(at),
      loose: this.loose(group),
      hasMove: (name) => this.#moves().has(name),
      mark: ({ kind, id, xml }) => {
        if (id === null) return null;
        if (kind === "bookmark") {
          const name = this.#bookmarkOf(id);
          return name === undefined ? null : `${/^<[^\s/>]+/u.exec(xml)?.[0] ?? ""} ${name}`;
        }
        if (kind === "move") {
          const name = [...this.#moves()].find(([, ids]) => ids.has(id))?.[0];
          return name === undefined ? null : `${/^<[^\s/>]+/u.exec(xml)?.[0] ?? ""} ${name}`;
        }
        const comment = kind === "start" || kind === "end" || kind === "ref" ? this.#comment(id) : null;
        return comment === null ? null : `${kind} ${comment}`;
      },
      object: (xml, key) => {
        const note = /^<w:(foot|end)noteReference\b[^>]*\sw:id="([^"]*)"/u.exec(xml);
        if (note !== null) return `⟦${this.#note(note[1] === "foot" ? "fn" : "en", note[2] ?? "")}⟧`;
        if (!key.startsWith("⟦") || !xml.startsWith("<")) return key;
        // An object is told by what is in it, in the first of the forms the file holds it in: programs name its element otherwise.
        const first = firstForm(xml);
        const words = [...first.matchAll(/<(?:w|m|a):t(?:\s[^>]*)?>([^<]*)</gu)].map((m) => decodeText(m[1] ?? "")).join(" ") + heldIn(first);
        const ids = [...first.matchAll(/\sr:\w+="([^"]+)"/gu)].map((m) => m[1]);
        const what = words !== "" && !key.includes("oMath") ? "⟦text⟧" : key;
        if (ids.length === 0) return `${what}${words}`;
        const rels = relationshipsOf(doc, story.part);
        return `${what}${words}${ids.map((id) => leadsWhere(doc, rels.find((r) => r.id === id))).join()}`;
      },
    };
  }
  #named: Map<string, Set<string>> | null = null;
  /** The moves that wait here, by their names and whose they are, each with the numbers of its two places. */
  #moves(): ReadonlyMap<string, ReadonlySet<string>> {
    if (this.#named !== null) return this.#named;
    this.#named = new Map();
    for (const [i, tag] of this.n.name.entries()) {
      if (tag !== "w:moveFromRangeStart" && tag !== "w:moveToRangeStart") continue;
      const name = ["name", "author", "date"].map((k) => attr(this.n, i, "w", k) ?? "").join("\u0001");
      this.#named.set(name, (this.#named.get(name) ?? new Set()).add(attr(this.n, i, "w", "id") ?? ""));
    }
    return this.#named;
  }
  /** The marks of moves that stand between paragraphs: a range begins with the paragraph behind its mark, and ends with the one before it. */
  loose(paras: readonly number[]): { readonly before: readonly number[]; readonly after: readonly number[] } {
    const [first, last] = [paras[0] ?? -1, paras.at(-1) ?? -1];
    if (!this.story.named.t.source.includes("<w:moveFromRange")) return { before: [], after: [] };
    const beside = children(this.n, this.n.t.parent[first] ?? -1);
    const isMark = (el: number | undefined): el is number => el !== undefined && /^w:move(?:From|To)Range(?:Start|End)$/u.test(this.n.name[el] ?? "");
    const isPara = (el: number): boolean => this.n.name[el] === "w:p";
    const [from, to] = [beside.indexOf(first), beside.indexOf(last)];
    const begins = (el: number): boolean => /Start$/u.test(this.n.name[el] ?? "");
    const [previous, next] = [beside.findLastIndex((el, k) => k < from && isPara(el)), beside.findIndex((el, k) => k > to && isPara(el))];
    const [above, below] = [beside.slice(previous + 1, from), beside.slice(to + 1, next < 0 ? undefined : next)].map((some) => some.filter(isMark)) as [number[], number[]];
    return { before: previous < 0 ? above : above.filter(begins), after: next < 0 ? below : below.filter((el) => !begins(el)) };
  }
  readonly #controls = new Map<number, Control>();
  control(el: number): Control {
    const had = this.#controls.get(el) ?? controlAt(this.n, el, this.leads(el));
    this.#controls.set(el, had);
    return had;
  }
  #given: ReturnType<typeof givenIn> | null = null;
  /** The names of the properties that a paragraph has of its own though its style gives them. */
  twice(p: number): ReadonlySet<string> {
    const para = this.#paras.get(p);
    const pPr = children(this.n, p).find((c) => this.n.name[c] === "w:pPr");
    if (para === undefined || pPr === undefined) return new Set();
    this.#given ??= givenIn(this.at.doc);
    return saidTwice(this.source(pPr), this.#given, paraLook({ ...this.at }, para).own.has("list level"));
  }
  /** The marks of bookmarks and comments in an element, as all three versions call them. */
  marksIn(el: number): string[] {
    const out: string[] = [];
    for (let i = el; i <= (this.n.t.pair[el] ?? el); i++) {
      const name = this.n.name[i] ?? "";
      const id = (): string => attr(this.n, i, "w", "id") ?? "";
      const is = /^w:bookmark(?:Start|End)$/u.test(name) ? this.#bookmarkOf(id()) : /^w:comment(?:RangeStart|RangeEnd|Reference)$/u.test(name) ? this.#anywhere(id()) : null;
      if (is != null) out.push(`${name} ${is}`);
    }
    return out;
  }
  /** A bookmark's name by its w:id, which its end has alone. */
  #bookmarkOf(id: string): string | undefined {
    this.#bookmarks ??= new Map(this.n.name.flatMap((name, i) => (name === "w:bookmarkStart" ? [[attr(this.n, i, "w", "id") ?? "", attr(this.n, i, "w", "name") ?? ""] as const] : [])));
    return this.#bookmarks.get(id);
  }
  /** What the pictures, links and the like in an element are: a picture that another took the place of keeps its markup. */
  leads(el: number): string {
    const xml = this.source(el);
    if (!/\sr:\w+="/u.test(xml)) return "";
    const rels = relationshipsOf(this.at.doc, this.story.part);
    return [...xml.matchAll(/\sr:\w+="([^"]+)"/gu)].flatMap((m) => {
      const to = rels.find((r) => r.id === m[1]);
      // What a page head says is told by its own lines, and not by the section that shows it.
      return to !== undefined && /\/(?:header|footer)$/u.test(to.type) ? [] : [leadsWhere(this.at.doc, to)];
    }).join();
  }
  look(el: number): Look {
    const name = this.n.name[el];
    const [row, cell, table] = [this.#rows.get(el), this.#cells.get(el), this.#tables.get(el)];
    if (name === "w:tr" && row !== undefined) return rowLook(row.row);
    if (name === "w:tc" && cell !== undefined) return cellLook(this.at, cell.cell, cell.row, cell.table);
    return name === "w:tbl" && table !== undefined ? tableLook(this.at, table) : NO_LOOK;
  }
  pages(sect: number): Look {
    return pagesLook(this.at, sect);
  }
}
/** The first of the forms that the file holds an object in, all of it: a drawing has forms of its own for where it stands. */
function firstForm(xml: string): string {
  let [depth, from] = [0, 0];
  for (const m of xml.matchAll(/<(\/?)mc:Choice\b[^>]*>/gu)) {
    if (m[1] === "" && depth++ === 0) from = m.index + m[0].length;
    if (m[1] === "/" && --depth === 0) return xml.slice(from, m.index);
  }
  return xml;
}
const NO_LOOK: Look = new Map();
const leadsWhere = (doc: OpenDocument, r: Relationship | undefined): string => (r === undefined ? "" : r.part === null ? r.target : (partStamp(doc, r.part) ?? r.part));
const EMU = 12_700;
function shapeOf(xml: string, anew: boolean): string {
  if (!/<(?:w:drawing|w:pict|w:object|mc:AlternateContent)\b/u.test(xml)) return "";
  const points = (v: string | undefined): string => String(Math.round(Number(v ?? 0) / EMU));
  const extent = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/u.exec(xml);
  if (anew) return extent === null ? "" : [points(extent[1]), points(extent[2])].join("|");
  const found = (what: RegExp): string => [...xml.matchAll(what)].map((m) => m[1] ?? "").join();
  return [points(extent?.[1]), points(extent?.[2]), found(/<wp:docPr\b[^>]*\sdescr="([^"]*)"/gu), found(/<a:srcRect\b([^>]*?)\/?>/gu), found(/<a:xfrm\b[^>]*\srot="(-?\d+)"/gu), [...xml.matchAll(/<wp:posOffset>(-?\d+)</gu)].map((m) => points(m[1])).join(), found(/<(?:pic|wps):spPr\b[^>]*>.*?<\/a:xfrm>(.*?)<\/(?:pic|wps):spPr>/gsu)].join("|");
}
