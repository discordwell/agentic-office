// What the form itself sets each box (objects/form-own.ts), read from the file as it came in: the revision before the
// file's first revision of ours, else the file as it stands. A save of ours that fits a value stores a smaller size in
// the widget's /DA (objects/da.ts), grows its /Rect or sets its field to wrap; a value written there again starts from
// the form's own (fill/form-own.ts), and the write checks let the box go back to it (objects/checks.ts). A file written
// whole holds each box as the form set it, and what a fit changed in one update of ours after it (notes/history.ts
// wholeOf). A box or flag another tool changed after a save of ours is the form's own from then on.
import type { ObjRef, PdfBox } from "@agentic-office/types";
import {
  daSize,
  drawnBy,
  grownFrom,
  keyOf,
  MULTILINE,
  numOf,
  openObjects,
  ourRevision,
  type FormOwn,
  type ObjectDoc,
} from "../objects/index.ts";
import { terminalFields } from "./fields.ts";
import { boxOf } from "./pages.ts";
import { at } from "./values.ts";

/** Each file's form as it came in and the end of the revision it was read in, so a file written from it reads it once. */
const kept = new WeakMap<ObjectDoc, { readonly end: number; readonly came: FormOwn }>();

/** What the form of one version of the file sets. */
function formIn(doc: ObjectDoc): FormOwn {
  const sizes = new Map<ObjRef, number>();
  const flags = new Map<ObjRef, { own: number | null; all: number }>();
  const boxes = new Map<ObjRef, PdfBox>();
  for (const f of terminalFields(doc)) {
    flags.set(f.ref, { own: numOf(at(doc, { t: "ref", v: f.ref }, "Ff")), all: f.flags });
    for (const w of f.widgets) {
      const widget = doc.get(w);
      const da = widget === null ? null : drawnBy(doc, widget);
      const size = da === null ? null : daSize(String.fromCharCode(...da));
      if (size !== null) sizes.set(w, size);
      const box = boxOf(doc, keyOf(widget, "Rect"));
      if (box !== null) boxes.set(w, box);
    }
  }
  return { sizes, flags, boxes };
}

function samePrefix(a: Uint8Array, b: Uint8Array, end: number): boolean {
  if (a.length < end || b.length < end) return false;
  for (let i = 0; i < end; i++) if (a[i] !== b[i]) return false;
  return true;
}

/** The form of the file cut after revision `i`; null when that does not open. */
async function formAfter(doc: ObjectDoc, i: number): Promise<FormOwn | null> {
  const cut = await openObjects(doc.bytes.subarray(0, doc.revisions[i]?.end ?? 0));
  return cut.ok ? formIn(cut.doc) : null;
}

/** What a fit changed in a form: the fields it set to wrap and the widgets it grew. */
interface Fitted {
  readonly wrapped: Set<ObjRef>;
  readonly grown: Set<ObjRef>;
}

/** What differs between two versions of the form as a fit changes it. */
function fittedBetween(was: FormOwn, now: FormOwn): Fitted {
  const wrapped = [...now.flags].flatMap(([ref, f]) => {
    const all = was.flags.get(ref)?.all ?? f.all;
    return (all & MULTILINE) === 0 && f.all === (all | MULTILINE) ? [ref] : [];
  });
  const grown = [...now.boxes].flatMap(([ref, box]) => {
    const from = was.boxes.get(ref);
    return from !== undefined && grownFrom(from, box) ? [ref] : [];
  });
  return { wrapped: new Set(wrapped), grown: new Set(grown) };
}

/**
 * What fits of ours changed since `came`, the form before revision `first`, the file's first of ours: what differs
 * now as a fit changes it, but for what another tool's revision changed so.
 */
async function fittedByUs(
  doc: ObjectDoc,
  first: number,
  came: FormOwn,
  now: FormOwn,
): Promise<Fitted> {
  const ours = fittedBetween(came, now);
  for (let i = first + 1; i < doc.revisions.length; i++) {
    if (ours.wrapped.size + ours.grown.size === 0) break;
    if (ourRevision(doc, i)) continue;
    const [before, after] = [await formAfter(doc, i - 1), await formAfter(doc, i)];
    if (before === null || after === null) return { wrapped: new Set(), grown: new Set() };
    const theirs = fittedBetween(before, after);
    for (const ref of theirs.wrapped) ours.wrapped.delete(ref);
    for (const ref of theirs.grown) ours.grown.delete(ref);
  }
  return ours;
}

/** `now` with each of `refs` as `came` has it. */
function asCame<T>(
  now: ReadonlyMap<ObjRef, T>,
  came: ReadonlyMap<ObjRef, T>,
  refs: ReadonlySet<ObjRef>,
): Map<ObjRef, T> {
  return new Map([...now].map(([ref, v]) => [ref, refs.has(ref) ? (came.get(ref) ?? v) : v]));
}

/** `earlier`: the file this one was written from, whose form it takes over when both came in the same. */
export async function formOwnOf(doc: ObjectDoc, earlier: ObjectDoc | null): Promise<FormOwn> {
  const first = doc.revisions.findIndex((_, i) => ourRevision(doc, i));
  const end =
    (first > 0 ? doc.revisions[first - 1] : doc.revisions.at(-1))?.end ?? doc.bytes.length;
  const now = formIn(doc);
  const was = earlier === null ? undefined : kept.get(earlier);
  let came: FormOwn = now;
  if (
    was !== undefined &&
    earlier !== null &&
    was.end === end &&
    samePrefix(earlier.bytes, doc.bytes, end)
  )
    came = was.came;
  else if (first > 0 && now.flags.size > 0) came = (await formAfter(doc, first - 1)) ?? now;
  kept.set(doc, { end, came });
  if (first <= 0) return came;
  const ours = await fittedByUs(doc, first, came, now);
  return {
    sizes: came.sizes,
    flags: asCame(now.flags, came.flags, ours.wrapped),
    boxes: asCame(now.boxes, came.boxes, ours.grown),
  };
}
