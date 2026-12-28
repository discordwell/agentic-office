// Page reads taken over from the file a write was built on. A save reads a file, appends one revision, or starts again
// from an earlier one (notes/history.ts), and reads the result cold, so a note on one page would cost a pass of PDFium
// over every page. A page whose content and resources, and every object they reach, neither
// file wrote after the revisions they share draws the same characters and objects, so its read is taken over; any
// other page is read again. Only a caller that names the earlier file gets this: a read that names none reads every
// page.
import type { ObjRef } from "@agentic-office/types";
import { sameValue, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { PageRead } from "./page-read.ts";
import type { PageNode } from "./pages.ts";

/** Each file's page reads, held while the file is; none for a page that no read of it asked for. */
const kept = new WeakMap<ObjectDoc, readonly (PageRead | undefined)[]>();

/** Keeps the reads of a file, those of pages that were left out beside what is kept of them. */
export function keepReads(doc: ObjectDoc, reads: readonly PageRead[], left: (page: number) => boolean = () => false): void {
  const had = kept.get(doc);
  kept.set(doc, reads.map((r, i) => (left(i) ? had?.[i] : r)));
}
export const keptReads = (doc: ObjectDoc): readonly (PageRead | undefined)[] | undefined => kept.get(doc);

/** How many revisions two files share from their start: the same bytes through the end of each. */
function sharedRevisions(a: ObjectDoc, b: ObjectDoc): number {
  let n = 0;
  while (
    n < a.revisions.length &&
    n < b.revisions.length &&
    a.revisions[n]?.end === b.revisions[n]?.end
  )
    n++;
  const end = n === 0 ? 0 : (a.revisions[n - 1]?.end ?? 0);
  for (let i = 0; i < end; i++) if (a.bytes[i] !== b.bytes[i]) return 0;
  return n;
}

/** Whether a value, or any object it reaches but the page tree, is written in a revision from `from` on. */
function writtenFrom(doc: ObjectDoc, from: number): (v: PdfValue | null | undefined) => boolean {
  const seen = new Map<ObjRef, boolean>();
  const walk = (v: PdfValue | null | undefined, depth: number): boolean => {
    if (v === null || v === undefined || depth > 64) return false;
    if (v.t === "ref") {
      const known = seen.get(v.v);
      if (known !== undefined) return known;
      seen.set(v.v, false);
      const changed = doc.revisionOf(v.v) >= from || walk(doc.get(v.v), depth + 1);
      seen.set(v.v, changed);
      return changed;
    }
    if (v.t === "array") return v.v.some((x) => walk(x, depth + 1));
    const dict = v.t === "dict" ? v.v : v.t === "stream" ? v.v.dict : null;
    if (dict === null) return false;
    for (const [k, x] of dict) if (k !== "Parent" && walk(x, depth + 1)) return true;
    return false;
  };
  return (v) => walk(v, 0);
}

const same = (a: PdfValue | null | undefined, b: PdfValue | null | undefined): boolean =>
  a === undefined || a === null
    ? b === undefined || b === null
    : b !== undefined && b !== null && sameValue(a, b);

/**
 * Each page's read in `earlier`, the file `doc` was written from, when the page is where it was and draws what it drew;
 * null when it may not, and for every page when `earlier` is null, was not read, or shares no revision with `doc`.
 */
export function earlierRead(
  doc: ObjectDoc,
  earlier: ObjectDoc | null,
): (node: PageNode, index: number) => PageRead | null {
  const reads = earlier === null ? undefined : kept.get(earlier);
  const shared = earlier === null || reads === undefined ? 0 : sharedRevisions(earlier, doc);
  if (earlier === null || reads === undefined || shared === 0) return () => null;
  const ours = writtenFrom(doc, shared);
  const theirs = writtenFrom(earlier, shared);
  const changed = (v: PdfValue | null | undefined): boolean => ours(v) || theirs(v);
  return (node, index) => {
    const r = reads[index];
    if (r === undefined || r.node.ref !== node.ref || r.node.rotate !== node.rotate) return null;
    if (r.node.boxes.crop.join() !== node.boxes.crop.join()) return null;
    const contents = node.dict.get("Contents");
    if (!same(r.node.dict.get("Contents"), contents) || !same(r.node.resources, node.resources))
      return null;
    if (changed(contents) || changed(node.resources)) return null;
    return { ...r, node };
  };
}
