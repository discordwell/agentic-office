// The outline and named destinations: bookmarks with their titles, open state, children and targets, and how
// many named destinations the file holds, which page operations keep.
import type { OutlineItem } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { toDisplayPoint, type PageNode } from "./pages.ts";
import {
  at,
  catalogOf,
  dictAt,
  nameAt,
  nameTree,
  numAt,
  resolve,
  textAt,
  textString,
} from "./values.ts";

type Target = OutlineItem["target"];

/** An explicit destination [page /XYZ left top zoom] or [page /FitH top]: its page and display top. */
function explicit(
  doc: ObjectDoc,
  dest: PdfValue | null,
  pages: ReadonlyMap<ObjRef, PageNode>,
): Target | null {
  const items = resolve(doc, dest);
  if (items?.t !== "array") return null;
  const page = pages.get(refOf(items.v[0]) ?? ("" as ObjRef));
  if (page === undefined) return null;
  const fit = resolve(doc, items.v[1]);
  const view = fit?.t === "name" ? fit.v : null;
  const yAt = view === "XYZ" ? 3 : view === "FitH" || view === "FitBH" ? 2 : -1;
  const y = yAt < 0 ? null : resolve(doc, items.v[yAt]);
  return { page: page.key, top: y?.t === "num" ? toDisplayPoint(page, 0, y.v).y : null };
}

function targetOf(doc: ObjectDoc, item: PdfValue, pages: ReadonlyMap<ObjRef, PageNode>): Target {
  const named = (v: PdfValue | null): Target | null => {
    if (v?.t === "name") return { named: v.v };
    if (v?.t === "str") return { named: textString(v.v) };
    return null;
  };
  const dest = at(doc, item, "Dest");
  if (dest !== null) return named(dest) ?? explicit(doc, dest, pages) ?? { action: "other" };
  const action = at(doc, item, "A");
  const s = nameAt(doc, action, "S");
  if (s === "GoTo") {
    const d = at(doc, action, "D");
    return named(d) ?? explicit(doc, d, pages) ?? { action: "other" };
  }
  if (s === "URI") return { action: "uri" };
  if (s === "JavaScript") return { action: "script" };
  return { action: "other" };
}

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
        target: targetOf(doc, v, byRef),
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
