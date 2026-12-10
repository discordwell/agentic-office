// Rules 1, 2 and 6 of the checks after each write: the base is a byte prefix of the new bytes, the new section
// holds only new objects and the named ones, each changed only in the keys its `why` allows, and its
// cross-reference section resolves. core/pdf/fill/verify.ts adds rules 3 to 5 and runs all six before a draft
// advances.
import type { ChangeWhy } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { daKind, daResized } from "./da.ts";
import type { ObjectChange, ObjectDoc } from "./layer.ts";
import {
  arrayOf,
  bytesOf,
  changedKeys,
  dictOf,
  keyOf,
  nameOf,
  numOf,
  refOf,
  sameValue,
  type PdfValue,
} from "./value.ts";

export type ObjectCheck =
  | { readonly ok: true }
  | {
      readonly ok: false;
      readonly check: "prefix" | "named_objects" | "xref";
      readonly ref: ObjRef | null;
      readonly detail: string;
    };

const OK: ObjectCheck = { ok: true };
const fail = (
  check: "prefix" | "named_objects" | "xref",
  ref: ObjRef | null,
  detail: string,
): ObjectCheck => ({
  ok: false,
  check,
  ref,
  detail,
});

const FILL = ["V", "AS", "AP", "I", "M"];
const FILL_FAMILY: ReadonlySet<ChangeWhy> = new Set(["fill", "xfa_shared", "calculation"]);
/** Rule 2: the keys of a changed dictionary each family may change. */
export const ALLOWED_KEYS: Readonly<Record<ChangeWhy, readonly string[]>> = {
  fill: FILL,
  xfa_shared: FILL,
  calculation: FILL,
  datasets: [],
  note: ["Annots", "K", "Nums", "Kids", "Limits", "ParentTreeNextKey"],
  // A printed note's box is laid out again for its new text, at the size that text takes.
  edit_note: ["Contents", "M", "Rect", "AP", "DA"],
  remove_note: ["Annots"],
  pages: ["Kids", "Count", "Parent", "Rotate", "Dest", "A", "D", "Names", "Limits"],
  bookmark: ["Title", "Parent", "Prev", "Next", "First", "Last", "Count", "Dest", "A", "C", "F"],
};

/** Rule 1: the base is an unchanged prefix of the new bytes, and they are longer. */
export function checkPrefix(base: Uint8Array, next: Uint8Array): ObjectCheck {
  if (next.length <= base.length)
    return fail(
      "prefix",
      null,
      `the new file has ${next.length} bytes, not more than the base's ${base.length}`,
    );
  for (let i = 0; i < base.length; i++)
    if (base[i] !== next[i]) return fail("prefix", null, `byte ${i} of the base changed`);
  return OK;
}

/** The objects whose current entry the new bytes' newest revision lists. */
export function newestObjects(next: ObjectDoc): ObjRef[] {
  const last = next.revisions.length - 1;
  return next.refs().filter((ref) => next.revisionOf(ref) === last);
}

/** Rule 2. `added` are the refs append gave the changes whose ref was "new". */
export function checkNamedObjects(
  base: ObjectDoc,
  next: ObjectDoc,
  changes: readonly Pick<ObjectChange, "ref" | "why">[],
  added: readonly ObjRef[],
): ObjectCheck {
  if (next.revisions.length !== base.revisions.length + 1)
    return fail(
      "named_objects",
      null,
      `the base has ${base.revisions.length} revisions and the new file ${next.revisions.length}, not one more`,
    );
  const named = new Map(changes.flatMap((c) => (c.ref === "new" ? [] : [[c.ref, c] as const])));
  const fresh = new Set(added);
  for (const ref of newestObjects(next)) {
    const before = base.get(ref);
    const after = next.get(ref);
    if (before === null) {
      if (!fresh.has(ref) && nameOf(keyOf(after, "Type")) !== "XRef")
        return fail("named_objects", ref, `object ${ref} is new and no change added it`);
      continue;
    }
    const change = named.get(ref);
    if (change === undefined)
      return fail("named_objects", ref, `object ${ref} was written again, and no change names it`);
    const why = differs(
      { base, next, named: new Set(named.keys()) },
      ref,
      change.why,
      before,
      after,
    );
    if (why !== null) return fail("named_objects", ref, why);
  }
  return OK;
}

/** The indirect arrays, strings and numbers each family may change: a fill writes none. */
const INDIRECT: Readonly<Record<ChangeWhy, readonly PdfValue["t"][]>> = {
  fill: [],
  xfa_shared: [],
  calculation: [],
  datasets: [],
  note: ["array"],
  edit_note: ["str"],
  remove_note: ["array"],
  pages: ["array", "num"],
  bookmark: ["str", "num"],
};

interface Pair {
  readonly base: ObjectDoc;
  readonly next: ObjectDoc;
  /** The objects the changes name. */
  readonly named: ReadonlySet<ObjRef>;
}

/** Why the object differs more than its family allows, or null. */
function differs(
  p: Pair,
  ref: ObjRef,
  why: ChangeWhy,
  before: PdfValue,
  after: PdfValue | null,
): string | null {
  if (after === null) return `object ${ref} is no longer in use`;
  if (sameValue(before, after)) return null;
  if (before.t === "stream") return streamDiffers(p, ref, why, before, after);
  if (before.t === "dict" && after.t === "dict") {
    const extra = changedKeys(before.v, after.v).filter(
      (k) =>
        !ALLOWED_KEYS[why].includes(k) &&
        !(k === "DA" && FILL_FAMILY.has(why) && resizedDa(p, before, after)) &&
        !(k === "Ff" && why === "fill" && wrapOnly(p.base, before, after)) &&
        !(k === "Rect" && why === "fill" && grownOnly(p, before, after)),
    );
    return extra.length === 0 ? null : `a ${why} changed /${extra.join(", /")} of object ${ref}`;
  }
  if (before.t === after.t && INDIRECT[why].includes(before.t)) return null;
  return `object ${ref} went from a ${before.t} to a ${after.t} under a ${why}, which changes no indirect ${before.t}`;
}

function streamDiffers(
  p: Pair,
  ref: ObjRef,
  why: ChangeWhy,
  before: PdfValue & { t: "stream" },
  after: PdfValue,
): string | null {
  if (after.t !== "stream") return `stream ${ref} became a ${after.t}`;
  if (why === "datasets")
    return isDatasets(p.base, ref) ? null : `stream ${ref} is not the XFA datasets packet`;
  if (FILL_FAMILY.has(why) && namedByAppearance(p, ref)) return null;
  const extra = changedKeys(before.v.dict, after.v.dict).filter(
    (k) => k !== "Length" && !ALLOWED_KEYS[why].includes(k),
  );
  const data = sameValue({ t: "str", v: before.v.raw }, { t: "str", v: after.v.raw });
  if (extra.length === 0 && data) return null;
  return `a ${why} changed stream ${ref}${data ? `'s /${extra.join(", /")}` : "'s data"}, which no changed widget's /AP names`;
}

/** True when `value`'s /AP names `ref`, at either level. */
function apNames(value: PdfValue | null, ref: ObjRef): boolean {
  const ap = dictOf(keyOf(value, "AP"));
  if (ap === null) return false;
  return [...ap.values()].some(
    (v) => refOf(v) === ref || [...(dictOf(v)?.values() ?? [])].some((s) => refOf(s) === ref),
  );
}

/**
 * True when a widget names `ref` in its /AP, and the widget or its field is an object the changes name: a widget the
 * newest revision writes, or a field's kid the update leaves as it was while its field's /V changes.
 */
function namedByAppearance(p: Pair, ref: ObjRef): boolean {
  if (newestObjects(p.next).some((holder) => apNames(p.next.get(holder), ref))) return true;
  return p.base.refs().some((holder) => {
    const value = p.base.get(holder);
    if (!apNames(value, ref)) return false;
    const parent = refOf(keyOf(value, "Parent"));
    return p.named.has(holder) || (parent !== null && p.named.has(parent));
  });
}

const direct = (doc: ObjectDoc, v: PdfValue | null): PdfValue | null =>
  v?.t === "ref" ? doc.get(v.v) : v;

/** The base's /AcroForm dictionary. */
function formOf(base: ObjectDoc): PdfValue | null {
  const root = refOf(keyOf(base.trailer, "Root"));
  return direct(base, keyOf(root === null ? null : base.get(root), "AcroForm"));
}

/** The /DA a widget was drawn by in the base: its own, else its field's or a parent's, else the form's. */
function drawnBy(base: ObjectDoc, widget: PdfValue): Uint8Array | null {
  let at: PdfValue | null = widget;
  for (let depth = 0; depth < 32 && at !== null; depth++) {
    const da = bytesOf(direct(base, keyOf(at, "DA")));
    if (da !== null) return da;
    at = direct(base, keyOf(at, "Parent"));
  }
  return bytesOf(direct(base, keyOf(formOf(base), "DA")));
}

const latin1Of = (bytes: Uint8Array): string => String.fromCharCode(...bytes);

/** Each fixed /DA kind of the base's form fields and widgets and the largest size it is set at (da.ts daKind). */
const kindSizes = new WeakMap<ObjectDoc, Map<string, number>>();
function largestOfKind(base: ObjectDoc, da: Uint8Array): number {
  let sizes = kindSizes.get(base);
  if (sizes === undefined) {
    const found = new Map<string, number>();
    const seen = new Set<ObjRef>();
    const visit = (v: PdfValue | null, depth: number): void => {
      const ref = refOf(v);
      if (ref === null || seen.has(ref) || depth > 32) return;
      seen.add(ref);
      const node = base.get(ref);
      const own = bytesOf(direct(base, keyOf(node, "DA")));
      const k = own === null ? null : daKind(latin1Of(own));
      if (k !== null) found.set(k.kind, Math.max(found.get(k.kind) ?? 0, k.size));
      for (const kid of arrayOf(direct(base, keyOf(node, "Kids"))) ?? []) visit(kid, depth + 1);
    };
    for (const f of arrayOf(direct(base, keyOf(formOf(base), "Fields"))) ?? []) visit(f, 0);
    sizes = found;
    kindSizes.set(base, sizes);
  }
  const k = daKind(latin1Of(da));
  return k === null ? 0 : (sizes.get(k.kind) ?? 0);
}

/**
 * The one /DA a fill may change: a widget the update redrew, whose /DA is the one it was drawn by with only its size
 * changed as daResized allows, raised to no more than the base sets its kind.
 */
function resizedDa(p: Pair, before: PdfValue, after: PdfValue): boolean {
  const now = bytesOf(direct(p.next, keyOf(after, "DA")));
  const was = drawnBy(p.base, before);
  const n = refOf(dictOf(keyOf(after, "AP"))?.get("N"));
  if (now === null || was === null || n === null) return false;
  return newestObjects(p.next).includes(n) && daResized(was, now, largestOfKind(p.base, was));
}

/** Bit 13 of /Ff, a text field that wraps; bit 25, a comb, which never does. */
const MULTILINE = 1 << 12;
const COMB = 1 << 24;

/** The /Ff a field has in the base: its own, else its nearest parent's, else 0. */
function flagsIn(base: ObjectDoc, field: PdfValue): number {
  let at: PdfValue | null = field;
  for (let depth = 0; depth < 32 && at !== null; depth++) {
    const ff = numOf(direct(base, keyOf(at, "Ff")));
    if (ff !== null) return ff;
    at = direct(base, keyOf(at, "Parent"));
  }
  return 0;
}

/**
 * The one flag a fill writes: a one-line text box set to wrap, its /Ff the base's with the multi-line bit
 * added and nothing else changed.
 */
function wrapOnly(base: ObjectDoc, before: PdfValue, after: PdfValue): boolean {
  const was = flagsIn(base, before);
  const now = numOf(direct(base, keyOf(after, "Ff")));
  return now !== null && (was & (MULTILINE | COMB)) === 0 && now === (was | MULTILINE);
}

/**
 * The one box a fill moves: a widget the update redrew, its /Rect the base's grown, never moved or shrunk on
 * any side, as fill/fit.ts grows a box within its printed cell.
 */
function grownOnly(p: Pair, before: PdfValue, after: PdfValue): boolean {
  const a = boxOf(before);
  const b = boxOf(after);
  const n = refOf(dictOf(keyOf(after, "AP"))?.get("N"));
  if (a === null || b === null || n === null || !newestObjects(p.next).includes(n)) return false;
  const holds =
    b.x0 <= a.x0 + 1e-3 && b.y0 <= a.y0 + 1e-3 && b.x1 >= a.x1 - 1e-3 && b.y1 >= a.y1 - 1e-3;
  return holds && (b.x1 - b.x0 > a.x1 - a.x0 || b.y1 - b.y0 > a.y1 - a.y0);
}

/** An annotation's /Rect, its corners in order; null when it is not four numbers. */
function boxOf(v: PdfValue): { x0: number; y0: number; x1: number; y1: number } | null {
  const r = (arrayOf(keyOf(v, "Rect")) ?? []).map((x) => numOf(x) ?? Number.NaN);
  if (r.length !== 4 || !r.every(Number.isFinite)) return null;
  const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = r;
  return { x0: Math.min(x0, x1), y0: Math.min(y0, y1), x1: Math.max(x0, x1), y1: Math.max(y0, y1) };
}

/** True when `ref` follows "datasets" in the base's /AcroForm /XFA array. */
function isDatasets(base: ObjectDoc, ref: ObjRef): boolean {
  const form = formOf(base);
  const xfa = keyOf(form, "XFA");
  if (refOf(xfa) === ref && base.get(ref)?.t === "stream") return true;
  const items = arrayOf(xfa?.t === "ref" ? base.get(xfa.v) : xfa) ?? [];
  return items.some(
    (v, i) =>
      refOf(items[i + 1]) === ref && String.fromCharCode(...(bytesOf(v) ?? [])) === "datasets",
  );
}

/**
 * Rule 6: the chain of the new bytes reads as written, with every entry at its own header; startxref names the new
 * section, which takes the base's last form; and every reference reachable from the new trailer and the new
 * revision's objects resolves, unless the base already left it dangling from its trailer, as real files do.
 */
export function checkXref(base: ObjectDoc, next: ObjectDoc): ObjectCheck {
  if (next.xref.repaired)
    return fail(
      "xref",
      null,
      `the new chain does not read as written: ${next.xref.problems.join("; ")}`,
    );
  if (next.xref.startxref < base.bytes.length)
    return fail("xref", null, `startxref ${next.xref.startxref} names a section inside the base`);
  const form = base.xref.last === "stream" ? "stream" : "table";
  if (next.xref.last !== form)
    return fail(
      "xref",
      null,
      `the new section is a ${next.xref.last}, not a ${form} after a ${base.xref.last}`,
    );
  const before = dangling(base, [base.trailer]);
  const roots = [next.trailer, ...newestObjects(next).map((r) => next.get(r))];
  const missing = [...dangling(next, roots)].find((r) => !before.has(r));
  if (missing === undefined) return OK;
  return fail(
    "xref",
    missing,
    base.get(missing) === null
      ? `the new revision names ${missing}, which does not resolve`
      : `${missing} resolves in the base and not in the new file, which still reaches it`,
  );
}

/** Every reference reachable from `roots` that does not resolve. */
function dangling(doc: ObjectDoc, roots: readonly (PdfValue | null)[]): Set<ObjRef> {
  const out = new Set<ObjRef>();
  const seen = new Set<ObjRef>();
  const todo = [...roots];
  for (let value = todo.pop(); value !== undefined; value = todo.pop())
    for (const ref of refsIn(value)) {
      if (seen.has(ref)) continue;
      seen.add(ref);
      const target = doc.get(ref);
      if (target === null) out.add(ref);
      else todo.push(target);
    }
  return out;
}

function refsIn(value: PdfValue | null): ObjRef[] {
  if (value === null) return [];
  if (value.t === "ref") return [value.v];
  const items = arrayOf(value) ?? [...(dictOf(value)?.values() ?? [])];
  return items.flatMap(refsIn);
}
