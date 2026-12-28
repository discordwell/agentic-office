// One page of a page list's result: the source page's own dictionary with what it inherited from its old page tree
// written into it, its turn added to its /Rotate, and its annotations but a signed signature's widget and a link to a
// page taken out. A link to a kept page goes to that page in the result, its destination written explicitly.
import type { ObjRef, PageTurn } from "@agentic-office/types";
import {
  dictOf,
  nameOf,
  pdfArray,
  pdfNum,
  pdfRef,
  refOf,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { resolve, type PageNode } from "../read/index.ts";
import type { Copier } from "./copy.ts";
import { destOf, destPage } from "../read/destinations.ts";

/** What a page brought: the notes, links and widgets it kept, and the links it left. */
export interface PageCount {
  notes: number;
  links: number;
  droppedLinks: number;
}

const NOT_NOTES: ReadonlySet<string> = new Set(["Widget", "Link", "Popup"]);

export interface AnnotPlan {
  readonly doc: ObjectDoc;
  /** Every page of the file, to the result's page or null. */
  readonly pages: ReadonlyMap<ObjRef, ObjRef | null>;
  /** Widgets no result carries: a signed signature's. */
  readonly dropped: ReadonlySet<ObjRef>;
}

/** The page's annotations as entries of its /Annots, a ref or a dictionary each. */
export function annotsOf(doc: ObjectDoc, node: PageNode): readonly PdfValue[] {
  const list = resolve(doc, node.dict.get("Annots"));
  return list?.t === "array" ? list.v : [];
}

/**
 * A link, by its reference or as the page's /Annots holds it, written with its destination explicit, where the file
 * names it or sends it through a GoTo action.
 */
export function linkInstead(doc: ObjectDoc, link: PdfValue): PdfValue | null {
  const d = dictOf(resolve(doc, link));
  if (d === null || nameOf(resolve(doc, d.get("Subtype"))) !== "Link") return null;
  const dest = destOf(doc, d);
  if (dest === null) return null;
  const next = new Map(d);
  next.delete("A");
  next.set("Dest", dest);
  return { t: "dict", v: next };
}

/** Whether an annotation goes: a dropped widget, or a link to a page of the file that was taken out. */
function goes(plan: AnnotPlan, entry: PdfValue): "kept" | "dropped" | "dead_link" {
  const ref = refOf(entry);
  if (ref !== null && plan.dropped.has(ref)) return "dropped";
  const d = dictOf(resolve(plan.doc, entry));
  if (d === null) return "dropped";
  if (nameOf(resolve(plan.doc, d.get("Subtype"))) !== "Link") return "kept";
  const page = destPage(destOf(plan.doc, d));
  return page !== null && plan.pages.has(page) && plan.pages.get(page) === null
    ? "dead_link"
    : "kept";
}

/** The kept annotations, translated, and what they were. */
export function keptAnnots(
  plan: AnnotPlan,
  node: PageNode,
  copy: Copier,
  count: PageCount,
): PdfValue[] {
  const out: PdfValue[] = [];
  for (const entry of annotsOf(plan.doc, node)) {
    const fate = goes(plan, entry);
    if (fate === "dead_link") count.droppedLinks++;
    if (fate !== "kept") continue;
    const sub = nameOf(resolve(plan.doc, dictOf(resolve(plan.doc, entry))?.get("Subtype")));
    if (sub === "Link") count.links++;
    else if (sub !== null && !NOT_NOTES.has(sub)) count.notes++;
    // An annotation with a reference is written by the copier, which asks for its link itself (write.ts).
    out.push(copy.value(refOf(entry) === null ? (linkInstead(plan.doc, entry) ?? entry) : entry));
  }
  return out;
}

const boxValue = (b: readonly number[]): PdfValue => pdfArray(b.map(pdfNum));

/**
 * The result's page dictionary: the page's own entries translated, the boxes and resources it inherited written into
 * it, under `parent`, turned by `turn` on top of its own /Rotate. `tagged`: its /StructParents stays.
 */
export function pageDict(
  node: PageNode,
  page: { readonly parent: ObjRef; readonly turn: PageTurn; readonly tagged: boolean },
  annots: readonly PdfValue[],
  copy: Copier,
): PdfValue {
  const out = new Map<string, PdfValue>();
  for (const [k, v] of node.dict) {
    if (k === "Parent" || k === "Annots" || k === "B") continue;
    if (k === "StructParents" && !page.tagged) continue;
    out.set(k, copy.value(v));
  }
  for (const k of node.inherited) {
    if (k === "MediaBox") out.set(k, boxValue(node.boxes.media));
    else if (k === "CropBox") out.set(k, boxValue(node.boxes.crop));
    else if (k === "Resources" && node.resources !== null) out.set(k, copy.value(node.resources));
  }
  const rotate = (node.rotate + page.turn) % 360;
  if (rotate === 0) out.delete("Rotate");
  else out.set("Rotate", pdfNum(rotate));
  if (annots.length > 0) out.set("Annots", pdfArray(annots));
  out.set("Parent", pdfRef(page.parent));
  return { t: "dict", v: out };
}

/** The refs of a file's page tree nodes that are not pages: the old tree, which no result carries. */
export function treeNodes(doc: ObjectDoc, root: PdfValue | null): Set<ObjRef> {
  const out = new Set<ObjRef>();
  const walk = (v: PdfValue | null | undefined, depth: number): void => {
    const ref = refOf(v ?? null);
    if (ref === null || out.has(ref) || depth > 64) return;
    const d = dictOf(doc.get(ref));
    const kids = resolve(doc, d?.get("Kids"));
    if (d === null || kids?.t !== "array" || nameOf(resolve(doc, d.get("Type"))) === "Page") return;
    out.add(ref);
    for (const k of kids.v) walk(k, depth + 1);
  };
  walk(root, 0);
  return out;
}
