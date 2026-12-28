// The outline and named destinations: bookmarks with their titles, open state, children and targets, and how
// many named destinations the file holds, which page operations keep.
import type { OutlineItem } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { targetOf } from "./destinations.ts";
import type { PageNode } from "./pages.ts";
import { at, catalogOf, dictAt, nameTree, numAt, resolve, textAt } from "./values.ts";

export function readOutline(doc: ObjectDoc, pages: readonly PageNode[]): OutlineItem[] {
  const byRef = new Map(pages.map((p) => [p.ref, p]));
  const seen = new Set<ObjRef>();
  const level = (first: PdfValue | null, depth: number): OutlineItem[] => {
    const out: OutlineItem[] = [];
    for (
      let v = first;
      v !== null && depth < 64;
      v = dictOf(resolve(doc, v))?.get("Next") ?? null
    ) {
      const ref = refOf(v);
      if (ref === null || seen.has(ref)) break;
      seen.add(ref);
      out.push({
        title: textAt(doc, v, "Title") ?? "",
        open: (numAt(doc, v, "Count") ?? 0) > 0,
        children: level(dictOf(resolve(doc, v))?.get("First") ?? null, depth + 1),
        target: targetOf(doc, dictOf(resolve(doc, v)) ?? new Map(), byRef),
      });
    }
    return out;
  };
  const outlines = dictAt(doc, catalogOf(doc), "Outlines");
  return level(outlines?.get("First") ?? null, 0);
}

/** Named destinations: the /Dests name tree and the older catalog /Dests dictionary. */
export function countDestinations(doc: ObjectDoc): number {
  const catalog = catalogOf(doc);
  const tree = nameTree(doc, at(doc, at(doc, catalog, "Names"), "Dests"));
  return tree.length + (dictAt(doc, catalog, "Dests")?.size ?? 0);
}
