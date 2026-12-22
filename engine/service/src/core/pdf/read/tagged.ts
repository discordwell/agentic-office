// The structure tree (ISO 32000-2 14.7): the facts the header prints, and for each page which structure element
// holds each marked-content id, so a tagged page takes its blocks and reading order from its tags.
import type { TagFacts } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { at, catalogOf, nameAt, resolve, textAt } from "./values.ts";

export interface StructElement {
  /** The standard type after the role map: "P", "H1", "LI", "Table". */
  readonly type: string;
  /** Its object; null for one that stands inside its parent's. */
  readonly ref: ObjRef | null;
  readonly parent: number;
  /** Depth-first order in the tree: the reading order. */
  readonly order: number;
  /** How many columns and rows a table's cell takes. */
  readonly spans?: { readonly cols: number; readonly rows: number };
}
export interface StructTree {
  readonly facts: TagFacts;
  readonly elements: readonly StructElement[];
  /** By page reference: each marked-content id's element. */
  readonly byPage: ReadonlyMap<ObjRef, ReadonlyMap<number, number>>;
}

export function roleMapped(doc: ObjectDoc, roleMap: PdfDict | null, type: string): string {
  let t = type;
  for (let hops = 0; hops < 8; hops++) {
    const next = resolve(doc, roleMap?.get(t));
    if (next?.t !== "name" || next.v === t) break;
    t = next.v;
  }
  return t;
}

/** A cell's ColSpan and RowSpan, from its attributes (ISO 32000-2 14.8.5.7): one where it names none. */
function spansOf(doc: ObjectDoc, cell: PdfDict): NonNullable<StructElement["spans"]> {
  const a = resolve(doc, cell.get("A"));
  const dicts = (a?.t === "array" ? a.v : a === null ? [] : [a]).map((v) => dictOf(resolve(doc, v)));
  const most = (key: string): number =>
    Math.max(
      1,
      ...dicts.map((d) => {
        const n = resolve(doc, d?.get(key));
        return n?.t === "num" && Number.isInteger(n.v) ? n.v : 1;
      }),
    );
  return { cols: most("ColSpan"), rows: most("RowSpan") };
}

export function readStructTree(doc: ObjectDoc): StructTree | null {
  const catalog = catalogOf(doc);
  const root = at(doc, catalog, "StructTreeRoot");
  if (dictOf(root) === null) return null;
  const roleMap = dictOf(at(doc, root, "RoleMap"));
  const elements: StructElement[] = [];
  const byPage = new Map<ObjRef, Map<number, number>>();
  const seen = new Set<PdfDict>();
  let widgets = 0;
  const mark = (page: ObjRef | null, mcid: number, element: number): void => {
    if (page === null) return;
    const map = byPage.get(page) ?? new Map<number, number>();
    if (!map.has(mcid)) map.set(mcid, element);
    byPage.set(page, map);
  };
  const kid = (value: PdfValue, element: number, page: ObjRef | null, depth: number): void => {
    if (value.t === "num") return mark(page, value.v, element);
    const d = dictOf(resolve(doc, value));
    if (d === null) return;
    const type = nameAt(doc, { t: "dict", v: d }, "Type");
    const pg = refOf(d.get("Pg")) ?? page;
    if (type === "MCR") {
      const mcid = resolve(doc, d.get("MCID"));
      if (mcid?.t === "num") mark(pg, mcid.v, element);
      return;
    }
    if (type === "OBJR") {
      if (nameAt(doc, d.get("Obj") ?? null, "Subtype") === "Widget") widgets++;
      return;
    }
    walk(d, refOf(value), element, pg, depth + 1);
  };
  const walk = (d: PdfDict, ref: ObjRef | null, parent: number, page: ObjRef | null, depth: number): void => {
    if (seen.has(d) || depth > 256) return;
    seen.add(d);
    const s = resolve(doc, d.get("S"));
    if (s?.t !== "name") return;
    const index = elements.length;
    const role = roleMapped(doc, roleMap, s.v);
    const cell = role === "TD" || role === "TH";
    elements.push({ type: role, ref, parent, order: index, ...(cell ? { spans: spansOf(doc, d) } : {}) });
    const k = resolve(doc, d.get("K"));
    const pg = refOf(d.get("Pg")) ?? page;
    for (const v of k?.t === "array" ? k.v : k === null ? [] : [d.get("K") as PdfValue])
      kid(v, index, pg, depth);
  };
  const top = resolve(doc, dictOf(root)?.get("K"));
  for (const v of top?.t === "array" ? top.v : top === null ? [] : [top]) {
    const d = dictOf(resolve(doc, v));
    if (d !== null) walk(d, refOf(v), -1, refOf(d.get("Pg")), 0);
  }
  return {
    facts: {
      elements: elements.length,
      lang: textAt(doc, catalog, "Lang"),
      widgetsTagged: widgets,
      roleMap: roleMap !== null && roleMap.size > 0,
    },
    elements,
    byPage,
  };
}

/** Types that are blocks of a page: an element of one of these holds a block, and a table is one block whole. */
const BLOCKS = new Set([
  "P",
  "H",
  "H1",
  "H2",
  "H3",
  "H4",
  "H5",
  "H6",
  "Title",
  "LI",
  "TOCI",
  "Caption",
  "BlockQuote",
  "Note",
  "Table",
  "Figure",
  "Formula",
  "Form",
  "Code",
  "FENote",
  "Aside",
]);

/**
 * The block-level element that holds an element: its nearest list item when it is inside one (the item's label and
 * body are one block), else its nearest block ancestor; the outermost table over either.
 */
export function blockElement(tree: StructTree, element: number): number | null {
  let nearest: number | null = null;
  let item: number | null = null;
  let table: number | null = null;
  for (let e = element, hops = 0; e >= 0 && hops < 256; hops++) {
    const el = tree.elements[e];
    if (el === undefined) break;
    if (el.type === "Table") table = e;
    else if (item === null && (el.type === "LI" || el.type === "TOCI")) item = e;
    else if (nearest === null && BLOCKS.has(el.type)) nearest = e;
    e = el.parent;
  }
  return table ?? item ?? nearest;
}

/** A tag's block kind. */
export function kindOfTag(
  type: string,
): "heading" | "paragraph" | "list_item" | "table" | "caption" | "other" {
  if (/^H\d?$|^Title$/u.test(type)) return "heading";
  if (type === "LI" || type === "TOCI") return "list_item";
  if (type === "Table") return "table";
  if (type === "Caption") return "caption";
  return type === "P" || type === "BlockQuote" || type === "Code" ? "paragraph" : "other";
}
