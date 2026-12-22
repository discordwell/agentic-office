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
import { blockAt, type NewLine } from "./index.ts";

/** The mark new letters are drawn inside: their element's type, and the number the page gives them. */
export interface LineMark {
  readonly type: string;
  readonly mcid: number;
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
  private readonly next: (value: PdfValue) => ObjRef;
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

  private constructor(doc: ObjectDoc, model: PdfModel, nodes: readonly PageNode[], next: (value: PdfValue) => ObjRef, root: ObjRef) {
    [this.doc, this.model, this.nodes, this.next, this.root] = [doc, model, nodes, next, root];
    const tree = { t: "ref", v: root } as const;
    this.parents = new Map(numberTree(doc, at(doc, tree, "ParentTree")).map((l) => [l.key, l.value]));
    this.nextKey = Math.max(numOf(at(doc, tree, "ParentTreeNextKey")) ?? 0, 1 + Math.max(-1, ...this.parents.keys()));
  }

  /** The tags of a file whose tree is an object of its own; null for a file with none. */
  static of(doc: ObjectDoc, model: PdfModel, nodes: readonly PageNode[], next: (value: PdfValue) => ObjRef): Tags | null {
    const root = refOf(dictOf(catalogOf(doc))?.get("StructTreeRoot"));
    return root === null || dictOf(doc.get(root)) === null ? null : new Tags(doc, model, nodes, next, root);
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

  /** The marks of a page's new lines, each with its element put into the tree. */
  marksOf(p: Page, index: number, lines: readonly NewLine[]): Map<NewLine, LineMark> {
    const slots = this.slotsOf(p.node);
    const marks = new Map<NewLine, LineMark>();
    for (const l of lines) {
      const [type, mcid] = [this.typeOf(p, l), this.free(p, slots)];
      const place = this.placeOf(p, index, l, slots);
      const ref = this.next(
        pdfDict([["Type", pdfName("StructElem")], ["S", pdfName(type)], ["P", pdfRef(place.parent)], ["Pg", pdfRef(p.node.ref)], ["K", pdfNum(mcid)]]),
      );
      this.put(ref, place);
      while (slots.length < mcid) slots.push(NULL);
      slots.push(pdfRef(ref));
      this.made.set(l, { ref, parent: place.parent });
      marks.set(l, { type, mcid });
    }
    return marks;
  }

  /** The page's key in the parent tree, a new one for a page that had none. */
  keyOf(node: PageNode): number {
    const key = numOf(resolve(this.doc, node.dict.get("StructParents"))) ?? this.nextKey++;
    this.keys.set(node.ref, key);
    return key;
  }

  /** The tree's objects as they are to be written; none where no line was put into it. */
  finish(): ObjectChange[] {
    if (this.made.size === 0) return [];
    for (const [page, key] of this.keys) this.parents.set(key, pdfArray(this.slots.get(page) ?? []));
    const nums = [...this.parents].sort(([a], [b]) => a - b).flatMap(([key, value]) => [pdfNum(key), value ?? NULL]);
    const tree = pdfRef(this.next(pdfDict([["Nums", pdfArray(nums)]])));
    const root = withKey(withKey(this.now(this.root) ?? pdfDict([]), "ParentTree", tree), "ParentTreeNextKey", pdfNum(this.nextKey));
    this.changed.set(this.root, root);
    return [...this.changed].map(([ref, value]) => ({ ref, value, why: "stamp" }));
  }
}
