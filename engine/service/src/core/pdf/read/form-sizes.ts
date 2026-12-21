// The size the form itself sets each widget's /DA, read from the file as it came in: the revision before the file's
// first revision of ours, else the file as it stands. A save of ours that drew a value smaller stores that size in the
// widget's /DA (objects/da.ts); a value written there again starts from the form's own size (fill/form-size.ts), and
// the write checks let the /DA go back to it (objects/checks.ts). A file written whole holds each box at the form's
// size, and a size a fit drew in one update of ours after it (notes/history.ts wholeOf).
import type { ObjRef } from "@agentic-office/types";
import { daSize, drawnBy, openObjects, ourRevision, type ObjectDoc } from "../objects/index.ts";
import { terminalFields } from "./fields.ts";

type Sizes = ReadonlyMap<ObjRef, number>;

/** Each file's sizes and the end of the revision they were read in, so a file written from it reads them once. */
const kept = new WeakMap<ObjectDoc, { readonly end: number; readonly sizes: Sizes }>();

function sizesIn(doc: ObjectDoc): Map<ObjRef, number> {
  const out = new Map<ObjRef, number>();
  for (const f of terminalFields(doc))
    for (const w of f.widgets) {
      const widget = doc.get(w);
      const da = widget === null ? null : drawnBy(doc, widget);
      const size = da === null ? null : daSize(String.fromCharCode(...da));
      if (size !== null) out.set(w, size);
    }
  return out;
}

function samePrefix(a: Uint8Array, b: Uint8Array, end: number): boolean {
  if (a.length < end || b.length < end) return false;
  for (let i = 0; i < end; i++) if (a[i] !== b[i]) return false;
  return true;
}

/** `earlier`: the file this one was written from, whose sizes it takes over when both came in the same. */
export async function formSizesOf(doc: ObjectDoc, earlier: ObjectDoc | null): Promise<Sizes> {
  const first = doc.revisions.findIndex((_, i) => ourRevision(doc, i));
  const end =
    (first > 0 ? doc.revisions[first - 1] : doc.revisions.at(-1))?.end ?? doc.bytes.length;
  const was = earlier === null ? undefined : kept.get(earlier);
  let sizes: Sizes;
  if (
    was !== undefined &&
    earlier !== null &&
    was.end === end &&
    samePrefix(earlier.bytes, doc.bytes, end)
  )
    sizes = was.sizes;
  else if (first <= 0 || terminalFields(doc).length === 0) sizes = sizesIn(doc);
  else {
    const cut = await openObjects(doc.bytes.subarray(0, end));
    sizes = sizesIn(cut.ok ? cut.doc : doc);
  }
  kept.set(doc, { end, sizes });
  return sizes;
}
