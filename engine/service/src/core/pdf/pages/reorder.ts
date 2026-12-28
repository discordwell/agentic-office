// A drawing's own pages put in another order, every object kept under its number: the page tree's list, the bookmarks
// and the tags are each put in the order of the pages they open or draw, so a page that moved is read where it stands.
// For a file whose page tree is one flat list, as LibreOffice writes; null for any other.
import type { ObjRef } from "@agentic-office/types";
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  pdfRef,
  refOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { catalogOf, resolve } from "../read/index.ts";
import { destOf, destPage } from "../read/destinations.ts";

type PlaceOf = (page: ObjRef | null) => number | null;

/** The items in the order of their places, an item with none staying after the one before it. */
function inPlace<T>(items: readonly T[], placeOf: (item: T) => number | null): T[] {
  let last = -1;
  const at = items.map((item, i) => ({ item, i, place: (last = placeOf(item) ?? last) }));
  return at.sort((a, b) => a.place - b.place || a.i - b.i).map((x) => x.item);
}

/** One level of bookmarks under `parent`, chained in the order of the pages they open. */
function bookmarks(doc: ObjectDoc, parent: ObjRef, placeOf: PlaceOf, out: Map<ObjRef, PdfValue>): void {
  const refs: ObjRef[] = [];
  let next = refOf(dictOf(doc.get(parent))?.get("First") ?? null);
  while (next !== null && !refs.includes(next)) {
    refs.push(next);
    next = refOf(dictOf(doc.get(next))?.get("Next") ?? null);
  }
  const dest = (r: ObjRef): number | null => placeOf(destPage(destOf(doc, dictOf(doc.get(r)) ?? new Map())));
  const sorted = inPlace(refs, dest);
  sorted.forEach((ref, i) => {
    const d = new Map(dictOf(out.get(ref) ?? doc.get(ref)));
    for (const [key, at] of [["Prev", i - 1], ["Next", i + 1]] as const) {
      const other = sorted[at];
      if (other === undefined) d.delete(key);
      else d.set(key, pdfRef(other));
    }
    out.set(ref, { t: "dict", v: d });
    bookmarks(doc, ref, placeOf, out);
  });
  const [first, last] = [sorted[0], sorted.at(-1)];
  const holder = out.get(parent) ?? doc.get(parent);
  if (first !== undefined && last !== undefined && holder !== null)
    out.set(parent, withKey(withKey(holder, "First", pdfRef(first)), "Last", pdfRef(last)));
}

/** The page a tag draws on: its own /Pg, or the first of its kids'. */
function tagPage(doc: ObjectDoc, value: PdfValue, depth = 0): ObjRef | null {
  const d = dictOf(resolve(doc, value));
  if (d === null || depth > 32) return null;
  const own = refOf(d.get("Pg") ?? null);
  if (own !== null) return own;
  const kids = resolve(doc, d.get("K"));
  for (const kid of kids?.t === "array" ? kids.v : kids === null ? [] : [kids]) {
    const page = tagPage(doc, kid, depth + 1);
    if (page !== null) return page;
  }
  return null;
}

/** The pages in `order`, each the index of one of the file's own, all of them named once. */
export function reordered(doc: ObjectDoc, order: readonly number[]): Uint8Array | null {
  const catalog = dictOf(catalogOf(doc));
  const tree = refOf(catalog?.get("Pages") ?? null);
  const node = tree === null ? null : doc.get(tree);
  const kids = arrayOf(resolve(doc, dictOf(node)?.get("Kids")));
  if (tree === null || node === null || kids === null || kids.length !== order.length) return null;
  const flat = kids.every((k) => nameOf(resolve(doc, dictOf(resolve(doc, k))?.get("Type"))) === "Page");
  const moved = order.flatMap((i) => kids[i] ?? []);
  if (!flat || new Set(order).size !== kids.length || moved.length !== kids.length) return null;
  const places = new Map(moved.map((k, i) => [refOf(k), i] as const));
  const placeOf: PlaceOf = (page) => places.get(page) ?? null;
  const changes = new Map<ObjRef, PdfValue>([[tree, withKey(node, "Kids", pdfArray(moved))]]);
  const outlines = refOf(catalog?.get("Outlines") ?? null);
  if (outlines !== null) bookmarks(doc, outlines, placeOf, changes);
  const tags = refOf(catalog?.get("StructTreeRoot") ?? null);
  const root = tags === null ? null : doc.get(tags);
  const drawn = arrayOf(resolve(doc, dictOf(root)?.get("K")));
  if (tags !== null && root !== null && drawn !== null)
    changes.set(tags, withKey(root, "K", pdfArray(inPlace(drawn, (k) => placeOf(tagPage(doc, k))))));
  const changed: ObjectChange[] = [...changes].map(([ref, value]) => ({ ref, value, why: "pages" }));
  return doc.rewrite(new Set(doc.refs()), changed);
}
