// New lines in a tagged file's structure tree (ISO 32000-2 14.7, 14.8): each an element of its own, a paragraph or a
// heading, beside the element of the line it follows, so a screen reader says it there and the page stays tagged whole.
// An element holds its marked content by a number; the parent tree gives, for each page, the element of each number.
import type { ObjRef } from "@agentic-office/types";
import { arrayOf, dictOf, numOf, pdfArray, pdfDict, pdfName, pdfNum, pdfRef, refOf, withKey, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, catalogOf, resolve, type PageNode, type PdfModel } from "../read/index.ts";
import { numberTree } from "../read/labels.ts";
import { contentStreams } from "../read/pages.ts";
import { readStructTree, roleMapped, type StructTree } from "../read/tagged.ts";
import { nameAt } from "../read/values.ts";
import type { Page } from "../words/page.ts";
import { lineChars } from "../words/printed.ts";
import type { NewLink } from "./annots.ts";
import type { Done } from "./done.ts";
import { blockAt, type NewLine } from "./lines.ts";
import type { RowAt } from "./rows.ts";
import { rowElement, rowLike, type MadeRow, type Tree } from "./tag-row.ts";

/** The mark new letters are drawn inside: their element's type, and the number the page gives them; null for an artifact. */
export interface LineMark {
  readonly type: string;
  readonly mcid: number | null;
}
interface News {
  readonly next: (value: PdfValue) => ObjRef;
  readonly hold: () => { ref: ObjRef; fill: (value: PdfValue) => void };
}
interface Place {
  readonly parent: ObjRef;
  readonly beside: ObjRef | null;
  readonly before: boolean;
}

/** What holds paragraphs and headings side by side. */
const HOLDS: ReadonlySet<string> = new Set(["Document", "DocumentFragment", "Part", "Art", "Sect", "Div", "Aside", "NonStruct"]);
const HEADING = /^H[1-6]$/u;
const DEEP = 64;
const NULL: PdfValue = { t: "null", v: null };

export class Tags {
  private readonly doc: ObjectDoc;
  private readonly news: News;
  private readonly nodes: readonly PageNode[];
  private readonly model: PdfModel;
  private readonly root: ObjRef;
  private readonly parents: Map<number, PdfValue | null>;
  private nextKey: number;
  /** The tree as the file had it, read when a page with no element of its own first asks. */
  private read: StructTree | null = null;
  /** The file's objects this change writes again, as they are now. */
  private readonly changed = new Map<ObjRef, PdfValue>();
  /** The element of each number of a page, as the parent tree lists them, of the pages looked at so far. */
  private readonly slots = new Map<ObjRef, PdfValue[]>();
  /** The key in the parent tree of each page written on. */
  private readonly keys = new Map<ObjRef, number>();
  private readonly made = new Map<NewLine, { readonly ref: ObjRef; readonly parent: ObjRef }>();
  /** The numbers of new links in the parent tree. */
  private readonly links = new Map<ObjRef, number>();

  private constructor(doc: ObjectDoc, model: PdfModel, nodes: readonly PageNode[], news: News, root: ObjRef) {
    [this.doc, this.model, this.nodes, this.news, this.root] = [doc, model, nodes, news, root];
    const tree = { t: "ref", v: root } as const;
    this.parents = new Map(numberTree(doc, at(doc, tree, "ParentTree")).map((l) => [l.key, l.value]));
    this.nextKey = Math.max(numOf(at(doc, tree, "ParentTreeNextKey")) ?? 0, 1 + Math.max(-1, ...this.parents.keys()));
  }

  /** The tags of a file whose tree is an object of its own; null for a file with none. */
  static of(doc: ObjectDoc, model: PdfModel, nodes: readonly PageNode[], news: News): Tags | null {
    const root = refOf(dictOf(catalogOf(doc))?.get("StructTreeRoot"));
    return root === null || dictOf(doc.get(root)) === null ? null : new Tags(doc, model, nodes, news, root);
  }

  private now(ref: ObjRef): PdfValue | null {
    return this.changed.get(ref) ?? this.doc.get(ref);
  }

  private slotsOf(node: PageNode): PdfValue[] {
    const key = numOf(resolve(this.doc, node.dict.get("StructParents")));
    const list = this.slots.get(node.ref) ?? [...(arrayOf(resolve(this.doc, this.parents.get(key ?? -1) ?? null)) ?? [])];
    this.slots.set(node.ref, list);
    return list;
  }

  /** A number none of the page's marks has. */
  private free(p: Page, slots: readonly unknown[]): number {
    const said = contentStreams(this.doc, p.node).flatMap((s) => {
      const data = this.doc.decoded(s);
      const text = data instanceof Uint8Array ? new TextDecoder("latin1").decode(data) : "";
      return [...text.matchAll(/\/MCID\s+(\d{1,9})/gu)].map((m) => Number(m[1]));
    });
    return 1 + [...said, ...p.chars.map((c) => c.mcid)].reduce((a, b) => Math.max(a, b), slots.length - 1);
  }

  private roleOf(ref: ObjRef): string {
    const roles = dictOf(at(this.doc, { t: "ref", v: this.root }, "RoleMap"));
    return roleMapped(this.doc, roles, nameAt(this.doc, this.now(ref), "S") ?? "");
  }

  /** The place beside the element that holds `element` where a paragraph may stand; null where the tree is broken. */
  private beside(element: ObjRef, before: boolean): Place | null {
    let e = element;
    for (let k = 0; k < DEEP; k++) {
      const parent = refOf(dictOf(this.now(e))?.get("P"));
      if (parent === null) return null;
      if (parent === this.root || HOLDS.has(this.roleOf(parent))) return { parent, beside: e, before };
      e = parent;
    }
    return null;
  }

  /** The element of a block of the page: that of the first letter of its last line that has one. */
  private elementAt(p: Page, block: number, slots: readonly PdfValue[]): ObjRef | null {
    for (const k of [...(p.page.blocks[block]?.lines ?? [])].reverse()) {
      const line = p.page.lines[k];
      for (const i of line === undefined ? [] : (lineChars(line, p.chars) ?? [])) {
        const found = refOf(slots[p.chars[i]?.mcid ?? -1]);
        if (found !== null) return found;
      }
    }
    return null;
  }

  /** The first or the last element a reader comes to on a page, as the file had it. */
  private endOf(node: PageNode, last: boolean): ObjRef | null {
    this.read ??= readStructTree(this.doc);
    const on = [...(this.read?.byPage.get(node.ref)?.values() ?? [])];
    const k = on.reduce((a, b) => (last ? Math.max(a, b) : Math.min(a, b)), on[0] ?? -1);
    return this.read?.elements[k]?.ref ?? null;
  }

  /** Beside the last element of the pages before, new ones among them, or the first of those after. */
  private fromPages(index: number): Place | null {
    for (const node of this.nodes.slice(0, index).reverse()) {
      const made = [...this.made].findLast(([l]) => this.nodes[l.page - 1] === node)?.[1];
      if (made !== undefined) return { parent: made.parent, beside: made.ref, before: false };
      const last = this.endOf(node, true);
      if (last !== null) return this.beside(last, false);
    }
    for (const node of this.nodes.slice(index + 1)) {
      const first = this.endOf(node, false);
      if (first !== null) return this.beside(first, true);
    }
    return null;
  }

  private placeOf(p: Page, index: number, l: NewLine, slots: readonly PdfValue[]): Place {
    for (let a = l.after; a !== null; a = a.after) {
      const made = this.made.get(a);
      if (made !== undefined) return { parent: made.parent, beside: made.ref, before: false };
    }
    for (let k = blockAt(p, l.under) ?? -1; k >= 0; k--) {
      const element = this.elementAt(p, k, slots);
      const place = element === null ? null : this.beside(element, false);
      if (place !== null) return place;
    }
    for (let k = 0; k < p.page.blocks.length; k++) {
      const element = this.elementAt(p, k, slots);
      const place = element === null ? null : this.beside(element, true);
      if (place !== null) return place;
    }
    return this.fromPages(index) ?? this.atEnd();
  }

  /** At the end of the document's own element, or of the tree where it has no such one. */
  private atEnd(): Place {
    const tops = this.kidsOf(this.root).flatMap((v) => refOf(v) ?? []);
    const [top, other] = tops;
    return { parent: top !== undefined && other === undefined && HOLDS.has(this.roleOf(top)) ? top : this.root, beside: null, before: false };
  }

  private kidsOf(ref: ObjRef): readonly PdfValue[] {
    const k = dictOf(this.now(ref))?.get("K") ?? null;
    return arrayOf(resolve(this.doc, k)) ?? (k === null || k.t === "null" ? [] : [k]);
  }

  private put(ref: ObjRef, { parent, beside, before }: Place): void {
    const kids = [...this.kidsOf(parent)];
    const k = beside === null ? -1 : kids.findIndex((v) => refOf(v) === beside);
    kids.splice(k < 0 ? kids.length : before ? k : k + 1, 0, pdfRef(ref));
    this.changed.set(parent, withKey(this.now(parent) ?? pdfDict([]), "K", pdfArray(kids)));
  }

  /** A heading's level is that of the page's headings, or of the file's first; the first where neither is tagged one. */
  private typeOf(p: Page, l: NewLine): string {
    if (l.heading === 0) return "P";
    const tags = (blocks: PdfModel["pages"][number]["blocks"]): string[] => blocks.flatMap((b) => (HEADING.test(b.tag ?? "") ? [b.tag ?? ""] : []));
    const over = tags(p.page.blocks.slice(0, (blockAt(p, l.under) ?? 0) + 1)).at(-1);
    return over ?? tags(this.model.pages.flatMap((x) => x.blocks))[0] ?? "H1";
  }

  /** The element of a line that is a row like one of the page's: as that one's is, next to it; null where it has none. */
  private rowOf(p: Page, d: Done, first: number, slots: readonly PdfValue[], links: readonly NewLink[]): { readonly place: Place; readonly row: MadeRow; readonly of: readonly (ObjRef | null)[] } | null {
    const { like, pieces, line: l } = d;
    if (like === null || d.there !== null) return null;
    const letters = like.row.cells.flat().flatMap((k) => (p.page.lines[k] === undefined ? [] : (lineChars(p.page.lines[k], p.chars) ?? [])));
    const own = new Set(letters.flatMap((i) => (p.chars[i] === undefined || p.chars[i].mcid < 0 ? [] : [p.chars[i].mcid])));
    const at = (mcid: number | undefined): ObjRef | null => refOf(slots[mcid ?? -1]);
    const of = pieces.map((x) => at(p.chars[x.of ?? -1]?.mcid));
    const beside = rowElement(this.tree, [...new Set([...own].flatMap((m) => at(m) ?? []))], p.node.ref, own);
    const over = l.after === null ? undefined : this.made.get(l.after);
    const parent = beside === null ? null : refOf(dictOf(this.now(beside))?.get("P"));
    if (beside === null || parent === null) return null;
    const by = Map.groupBy(of.flatMap((e) => e ?? []).map((e, k) => ({ e, mcid: first + k })), (x) => x.e);
    const row = rowLike(this.tree, beside, parent, {
      page: p.node.ref,
      marks: new Map([...by].map(([e, xs]) => [e, xs.map((x) => x.mcid)])),
      links: new Map(links.flatMap((x) => (x.of === null ? [] : [[x.of, x.ref] as const]))),
    });
    const place = over?.parent === parent ? { parent, beside: over.ref, before: false } : { parent, beside, before: !like.under };
    return row === null || of.some((e) => e !== null && !row.elements.has(e)) ? null : { place, row, of };
  }

  private get tree(): Tree {
    const { doc, root, news } = this;
    return { doc, root, now: (r) => this.now(r), kidsOf: (r) => this.kidsOf(r), roleOf: (r) => this.roleOf(r), hold: news.hold };
  }

  /**
   * The marks of a page's new lines, one for each of their pieces, each line with its element put into the tree;
   * `links`: the new links of each.
   */
  marksOf(p: Page, index: number, lines: readonly Done[], links: ReadonlyMap<NewLine, readonly NewLink[]>): Map<NewLine, readonly LineMark[]> {
    const slots = this.slotsOf(p.node);
    const marks = new Map<NewLine, readonly LineMark[]>();
    for (const d of lines) {
      const [l, first] = [d.line, this.free(p, slots)];
      while (slots.length < first) slots.push(NULL);
      const mended = d.there === null ? null : this.mended(p, d, d.there, first, slots, links.get(l) ?? []);
      if (mended !== null) {
        marks.set(l, mended);
        continue;
      }
      const as = this.rowOf(p, d, first, slots, links.get(l) ?? []);
      const [ref, place] = as === null ? this.plain(p, index, d, first, slots) : [as.row.ref, as.place];
      this.put(ref, place);
      this.made.set(l, { ref, parent: place.parent });
      let mcid = first;
      const each = (d.lacks ?? d.pieces).map((_, k): LineMark => {
        const of = as?.of[k];
        // What the row beside it draws outside its element, as an entry's dots, is no part of the new one's either.
        if (of === null) return { type: "Artifact", mcid: null };
        const element = as?.row.elements.get(of ?? ("" as ObjRef)) ?? { ref, type: this.typeOf(p, l) };
        slots.push(pdfRef(element.ref));
        return { type: element.type, mcid: mcid++ };
      });
      marks.set(l, each);
      for (const [link, element] of as?.row.links ?? []) {
        this.links.set(link, this.nextKey);
        this.parents.set(this.nextKey++, pdfRef(element));
      }
    }
    return marks;
  }

  /** The marks of what an entry lacked, in the element that holds its words, with its new link; null where it has none. */
  private mended(p: Page, d: Done, there: RowAt, first: number, slots: PdfValue[], links: readonly NewLink[]): readonly LineMark[] | null {
    const line = p.page.lines[there.cells.flat()[0] ?? -1];
    const own = (line === undefined ? null : lineChars(line, p.chars))?.flatMap((i) => refOf(slots[p.chars[i]?.mcid ?? -1]) ?? [])[0];
    if (own === undefined) return d.lacks?.length === 0 ? [] : null;
    const type = nameAt(this.doc, this.now(own), "S") ?? "P";
    const lacks = d.lacks ?? [];
    slots.push(...lacks.map(() => pdfRef(own)));
    const linked = links.map(({ ref }) => {
      const objr = pdfDict([["Type", pdfName("OBJR")], ["Obj", pdfRef(ref)], ["Pg", pdfRef(p.node.ref)]]);
      const element = this.news.next(pdfDict([["Type", pdfName("StructElem")], ["S", pdfName("Link")], ["P", pdfRef(own)], ["Pg", pdfRef(p.node.ref)], ["K", pdfArray([objr])]]));
      this.links.set(ref, this.nextKey);
      this.parents.set(this.nextKey++, pdfRef(element));
      return pdfRef(element);
    });
    const kids = [...this.kidsOf(own), ...lacks.map((_, k) => pdfNum(first + k)), ...linked];
    this.changed.set(own, withKey(this.now(own) ?? pdfDict([]), "K", pdfArray(kids)));
    return lacks.map((_, k) => ({ type, mcid: first + k }));
  }

  /** An element of its own for a line that is no row, and its place. */
  private plain(p: Page, index: number, d: Done, first: number, slots: readonly PdfValue[]): [ObjRef, Place] {
    const place = this.placeOf(p, index, d.line, slots);
    const mcids = (d.lacks ?? d.pieces).map((_, k) => pdfNum(first + k));
    const value = pdfDict([["Type", pdfName("StructElem")], ["S", pdfName(this.typeOf(p, d.line))], ["P", pdfRef(place.parent)], ["Pg", pdfRef(p.node.ref)], ["K", pdfArray(mcids)]]);
    return [this.news.next(value), place];
  }

  /** A new link's number in the parent tree; null for one no element holds. */
  readonly keyOfLink = (link: ObjRef): number | null => this.links.get(link) ?? null;

  /** The page's key in the parent tree, a new one for a page that had none. */
  keyOf(node: PageNode): number {
    const key = numOf(resolve(this.doc, node.dict.get("StructParents"))) ?? this.nextKey++;
    this.keys.set(node.ref, key);
    return key;
  }

  /** The tree's objects as they are to be written; none where no line was put into it. */
  finish(): ObjectChange[] {
    if (this.changed.size === 0) return [];
    for (const [page, key] of this.keys) this.parents.set(key, pdfArray(this.slots.get(page) ?? []));
    const nums = [...this.parents].sort(([a], [b]) => a - b).flatMap(([key, value]) => [pdfNum(key), value ?? NULL]);
    const tree = pdfRef(this.news.next(pdfDict([["Nums", pdfArray(nums)]])));
    const root = withKey(withKey(this.now(this.root) ?? pdfDict([]), "ParentTree", tree), "ParentTreeNextKey", pdfNum(this.nextKey));
    this.changed.set(this.root, root);
    return [...this.changed].map(([ref, value]) => ({ ref, value, why: "stamp" }));
  }
}
