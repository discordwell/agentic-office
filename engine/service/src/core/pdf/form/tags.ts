// What a tagged file's structure tree says of each widget (ISO 32000-2 14.7, from memory): the
// element that holds the widget's OBJR, and from it the label: a Lbl sibling's text, the other text of its table
// cell, or its /Alt. The element's own marked text is not a label: in tagged government forms it holds stray
// characters of the print around the box. The nearest Sect or Part above it, with the text of its first heading, is
// the widget's section. Text is the page's characters in the elements' marked content.
import type { EngineDoc } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { at, catalogOf, resolve, type PageNode } from "../read/index.ts";
import { nameAt, numAt, textAt } from "../read/values.ts";

interface Element {
  readonly type: string;
  readonly parent: number;
  readonly alt: string | null;
  readonly kids: number[];
  /** Marked content directly in the element: its page and id. */
  readonly mcids: { readonly page: ObjRef; readonly mcid: number }[];
}

export interface TagIndex {
  readonly labelOf: (widget: ObjRef) => string | null;
  readonly sectionOf: (widget: ObjRef) => { readonly id: number; readonly title: string } | null;
}

const HEADING = /^(?:H\d?|Title)$/u;

function roleOf(doc: ObjectDoc, roleMap: PdfDict | null, type: string): string {
  let t = type;
  for (let hops = 0; hops < 8; hops++) {
    const next = resolve(doc, roleMap?.get(t));
    if (next?.t !== "name" || next.v === t) break;
    t = next.v;
  }
  return t;
}

/** The structure tree's elements, and which element holds each widget's OBJR. */
function walkTree(doc: ObjectDoc): { elements: Element[]; byWidget: Map<ObjRef, number> } | null {
  const root = at(doc, catalogOf(doc), "StructTreeRoot");
  if (dictOf(root) === null) return null;
  const roleMap = dictOf(at(doc, root, "RoleMap"));
  const elements: Element[] = [];
  const byWidget = new Map<ObjRef, number>();
  const seen = new Set<PdfDict>();
  const mark = (parent: number, page: ObjRef | null, mcid: number | null): void => {
    if (page !== null && mcid !== null) elements[parent]?.mcids.push({ page, mcid });
  };
  const kidsOf = (d: PdfDict): readonly PdfValue[] => {
    const k = resolve(doc, d.get("K"));
    if (k === null) return [];
    return k.t === "array" ? k.v : [d.get("K") as PdfValue];
  };
  const element = (d: PdfDict, parent: number, page: ObjRef | null, depth: number): void => {
    const dv: PdfValue = { t: "dict", v: d };
    const s = nameAt(doc, dv, "S");
    if (s === null) return;
    const index = elements.length;
    elements.push({
      type: roleOf(doc, roleMap, s),
      parent,
      alt: textAt(doc, dv, "Alt"),
      kids: [],
      mcids: [],
    });
    elements[parent]?.kids.push(index);
    for (const v of kidsOf(d)) visit(v, index, page, depth + 1);
  };
  const visit = (value: PdfValue, parent: number, page: ObjRef | null, depth: number): void => {
    if (value.t === "num") return mark(parent, page, value.v);
    const d = dictOf(resolve(doc, value));
    if (d === null || seen.has(d) || depth > 256) return;
    seen.add(d);
    const pg = refOf(d.get("Pg")) ?? page;
    const dv: PdfValue = { t: "dict", v: d };
    const type = nameAt(doc, dv, "Type");
    if (type === "MCR") return mark(parent, pg, numAt(doc, dv, "MCID"));
    const obj = refOf(d.get("Obj"));
    if (type === "OBJR" && obj !== null && parent >= 0 && !byWidget.has(obj))
      byWidget.set(obj, parent);
    if (type !== "OBJR") element(d, parent, pg, depth);
  };
  const top = resolve(doc, dictOf(root)?.get("K"));
  for (const v of top?.t === "array" ? top.v : top === null ? [] : [top]) visit(v, -1, null, 0);
  return { elements, byWidget };
}

/** Every marked-content id's text on the pages the tree names, read from PDFium's characters. */
async function markedText(
  engine: EngineDoc,
  nodes: readonly PageNode[],
  pages: ReadonlySet<ObjRef>,
): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  for (const [i, node] of nodes.entries()) {
    if (!pages.has(node.ref) || i >= engine.pageCount) continue;
    // A blank, PDFium's generated ones included, separates the words of the next marked character.
    let blank = false;
    for (const c of await engine.chars(i)) {
      if (c.ch.trim() === "") {
        blank = true;
        continue;
      }
      if (c.mcid >= 0) {
        const key = `${node.ref}#${c.mcid}`;
        const before = out.get(key) ?? "";
        out.set(key, `${before}${blank && before !== "" ? " " : ""}${c.ch}`);
      }
      blank = false;
    }
  }
  return out;
}

export async function readTags(
  doc: ObjectDoc,
  engine: EngineDoc,
  nodes: readonly PageNode[],
): Promise<TagIndex | null> {
  const tree = walkTree(doc);
  if (tree === null || tree.byWidget.size === 0) return null;
  const { elements, byWidget } = tree;
  const pages = new Set(elements.flatMap((e) => e.mcids.map((m) => m.page)));
  const marked = await markedText(engine, nodes, pages);
  const textOf = (e: number, skip: number | null = null, depth = 0): string => {
    const el = elements[e];
    if (el === undefined || e === skip || depth > 64) return "";
    const own = el.mcids.map((m) => marked.get(`${m.page}#${m.mcid}`) ?? "");
    const kids = el.kids.map((k) => textOf(k, skip, depth + 1));
    return [...own, ...kids].join(" ").replace(/\s+/gu, " ").trim();
  };
  const ancestor = (e: number, types: RegExp): number | null => {
    for (let x = elements[e]?.parent ?? -1, hops = 0; x >= 0 && hops < 256; hops++) {
      if (types.test(elements[x]?.type ?? "")) return x;
      x = elements[x]?.parent ?? -1;
    }
    return null;
  };
  const holders = [...byWidget.values()];
  const inside = (e: number, under: number): boolean => {
    for (let x = e, hops = 0; x >= 0 && hops < 256; hops++, x = elements[x]?.parent ?? -1)
      if (x === under) return true;
    return false;
  };
  const widgetsIn = (e: number): number => holders.filter((h) => inside(h, e)).length;
  const firstHeading = (e: number, depth = 0): number | null => {
    for (const k of elements[e]?.kids ?? []) {
      if (HEADING.test(elements[k]?.type ?? "")) return k;
      const deeper = depth < 8 ? firstHeading(k, depth + 1) : null;
      if (deeper !== null) return deeper;
    }
    return null;
  };
  return {
    labelOf(widget) {
      const e = byWidget.get(widget);
      if (e === undefined) return null;
      const el = elements[e];
      const lbl = elements[el?.parent ?? -1]?.kids.find((k) => elements[k]?.type === "Lbl");
      const td = ancestor(e, /^T[DH]$/u);
      // A cell that holds several boxes names none of them in particular.
      const cell = td !== null && widgetsIn(td) === 1 ? td : null;
      const candidates = [
        lbl === undefined ? "" : textOf(lbl),
        cell === null ? "" : textOf(cell, e),
        el?.alt ?? "",
      ];
      return candidates.find((t) => t.trim() !== "") ?? null;
    },
    sectionOf(widget) {
      const e = byWidget.get(widget);
      const sect = e === undefined ? null : ancestor(e, /^(?:Sect|Part)$/u);
      const head = sect === null ? null : firstHeading(sect);
      const title = head === null ? "" : textOf(head);
      return sect === null || title === "" ? null : { id: sect, title };
    },
  };
}
