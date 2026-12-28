// Rules 1, 2 and 6 of the checks after each write: the base is a byte prefix of the new bytes, the new section
// holds only new objects and the named ones, each changed only in the keys its `why` allows, and its
// cross-reference section resolves. core/pdf/fill/verify.ts adds rules 3 to 5 and runs all six before a draft
// advances.
import type { ChangeWhy } from "@agentic-office/contracts";
import type { ObjRef, PdfBox } from "@agentic-office/types";
import { daResized } from "./da.ts";
import { grownFrom, MULTILINE, NO_FORM, sameBox, type FormOwn } from "./form-own.ts";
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

const FILL = ["V", "AS", "AP", "I", "TI", "M"];
const FILL_FAMILY: ReadonlySet<ChangeWhy> = new Set(["fill", "xfa_shared", "calculation"]);
/** Rule 2: the keys of a changed dictionary each family may change. */
export const ALLOWED_KEYS: Readonly<Record<ChangeWhy, readonly string[]>> = {
  fill: FILL,
  xfa_shared: FILL,
  calculation: FILL,
  datasets: [],
  note: ["Annots", "K", "Nums", "Kids", "Limits", "ParentTreeNextKey"],
  // A printed note's box is laid out again for its new text, at the size that text takes, and drawn with no border; a
  // mark or an icon in a new ink takes its colour /C and is drawn again (notes/write.ts recoloured).
  edit_note: ["Contents", "M", "Rect", "AP", "DA", "BS", "C"],
  remove_note: ["Annots"],
  relay: ["Annots"],
  // A page a stamp is written on; its /Annots too when a note of the same turn adds to them.
  stamp: ["Contents", "Resources", "Annots"],
  pages: ["Kids", "Count", "Parent", "Rotate", "Dest", "A", "D", "Names", "Limits"],
  bookmark: ["Title", "Parent", "Prev", "Next", "First", "Last", "Count", "Dest", "A", "C", "F"],
  // The /AcroForm loses its /XFA and /Perms its usage rights signature (fill/xfa.ts XFA_OUT); a catalog that holds
  // either directly changes it so alone (lostOnly).
  xfa_out: ["XFA", "UR3", "UR"],
  // The /AcroForm loses /NeedAppearances (fill/own-looks.ts); a catalog that holds it directly changes it so alone.
  need_appearances_out: ["NeedAppearances"],
  // The form's font list, an object of its own, gains /ZaDb (fill/own-looks.ts).
  tick_font_in: ["ZaDb"],
};
/** What a catalog's direct dictionaries may lose under each family that takes keys out of them, and nothing else. */
const LOST_KEYS: Partial<Record<ChangeWhy, ReadonlyMap<string, readonly string[]>>> = {
  xfa_out: new Map([
    ["AcroForm", ["XFA"]],
    ["Perms", ["UR3", "UR"]],
  ]),
  need_appearances_out: new Map([["AcroForm", ["NeedAppearances"]]]),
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

/**
 * Rule 2. `added` are the refs append gave the changes whose ref was "new"; `form`, what the form itself sets each box,
 * which a fill may set it back to.
 */
export function checkNamedObjects(
  base: ObjectDoc,
  next: ObjectDoc,
  changes: readonly Pick<ObjectChange, "ref" | "why">[],
  added: readonly ObjRef[],
  form: FormOwn = NO_FORM,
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
      { base, next, named: new Set(named.keys()), form },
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
  relay: ["array"],
  stamp: [],
  pages: ["array", "num"],
  bookmark: ["str", "num"],
  xfa_out: [],
  need_appearances_out: [],
  tick_font_in: [],
};

interface Pair {
  readonly base: ObjectDoc;
  readonly next: ObjectDoc;
  /** The objects the changes name. */
  readonly named: ReadonlySet<ObjRef>;
  /** What the form itself sets each box (read/form-own.ts). */
  readonly form: FormOwn;
}

const isAnnot = (v: PdfValue): boolean => v.t === "dict" && keyOf(v, "Subtype") !== null && (keyOf(v, "Rect") !== null || nameOf(keyOf(v, "Subtype")) === "Popup");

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
  // A mark that is changed as asked, or put back as another file has it, may have any key of it changed.
  if (why === "relay" && isAnnot(before) && isAnnot(after)) return null;
  // One taken out is nothing, for whatever else of the file still names it.
  if (why === "remove_note" && isAnnot(before) && after.t === "null") return null;
  if (before.t === "stream") return streamDiffers(p, ref, why, before, after);
  if (before.t === "dict" && after.t === "dict") {
    const extra = changedKeys(before.v, after.v).filter(
      (k) =>
        !ALLOWED_KEYS[why].includes(k) &&
        !(k === "DA" && FILL_FAMILY.has(why) && resizedDa(p, ref, before, after)) &&
        !(k === "Ff" && why === "fill" && wrapOnly(p, ref, before, after)) &&
        !(k === "Rect" && why === "fill" && fittedBox(p, ref, before, after)) &&
        !lostOnly(why, before, after, k),
    );
    return extra.length === 0 ? null : `a ${why} changed /${extra.join(", /")} of object ${ref}`;
  }
  if (before.t === after.t && INDIRECT[why].includes(before.t)) return null;
  return `object ${ref} went from a ${before.t} to a ${after.t} under a ${why}, which changes no indirect ${before.t}`;
}

/** A catalog whose direct dictionary `key` lost some of the keys LOST_KEYS gives it under `why`, and nothing else. */
function lostOnly(why: ChangeWhy, before: PdfValue, after: PdfValue, key: string): boolean {
  const gone = LOST_KEYS[why]?.get(key);
  const [a, b] = [dictOf(keyOf(before, key)), dictOf(keyOf(after, key))];
  if (gone === undefined || a === null || b === null || gone.some((g) => b.has(g))) return false;
  const keys = changedKeys(a, b);
  return keys.length > 0 && keys.every((g) => gone.includes(g));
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
function apNames(doc: ObjectDoc, value: PdfValue | null, ref: ObjRef): boolean {
  const ap = dictOf(direct(doc, keyOf(value, "AP")));
  if (ap === null) return false;
  return [...ap.values()].some(
    (v) => refOf(v) === ref || [...(dictOf(direct(doc, v))?.values() ?? [])].some((s) => refOf(s) === ref),
  );
}

/**
 * True when a widget names `ref` in its /AP, and the widget or its field is an object the changes name: a widget the
 * newest revision writes, or a field's kid the update leaves as it was while its field's /V changes.
 */
function namedByAppearance(p: Pair, ref: ObjRef): boolean {
  if (newestObjects(p.next).some((holder) => apNames(p.next, p.next.get(holder), ref))) return true;
  return p.base.refs().some((holder) => {
    const value = p.base.get(holder);
    if (!apNames(p.base, value, ref)) return false;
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
export function drawnBy(base: ObjectDoc, widget: PdfValue): Uint8Array | null {
  let at: PdfValue | null = widget;
  for (let depth = 0; depth < 32 && at !== null; depth++) {
    const da = bytesOf(direct(base, keyOf(at, "DA")));
    if (da !== null) return da;
    at = direct(base, keyOf(at, "Parent"));
  }
  return bytesOf(direct(base, keyOf(formOf(base), "DA")));
}

/**
 * The one /DA a fill may change: a widget the update redrew, whose /DA is the one it was drawn by with only its size
 * changed as daResized allows, from that size or from the one the form itself sets the widget.
 */
function resizedDa(p: Pair, ref: ObjRef, before: PdfValue, after: PdfValue): boolean {
  const now = bytesOf(direct(p.next, keyOf(after, "DA")));
  const was = drawnBy(p.base, before);
  const n = refOf(dictOf(keyOf(after, "AP"))?.get("N"));
  if (now === null || was === null || n === null) return false;
  return newestObjects(p.next).includes(n) && daResized(was, now, p.form.sizes.get(ref) ?? null);
}

/** Bit 25 of /Ff, a comb, which never wraps. */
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
 * The one flag a fill writes: a one-line text box set to wrap, its /Ff the base's with the multi-line bit added and
 * nothing else changed; or that bit taken off a box a save of ours set to wrap, its /Ff the form's own again.
 */
function wrapOnly(p: Pair, ref: ObjRef, before: PdfValue, after: PdfValue): boolean {
  const was = flagsIn(p.base, before);
  const now = numOf(direct(p.base, keyOf(after, "Ff")));
  if (now !== null && (was & (MULTILINE | COMB)) === 0 && now === (was | MULTILINE)) return true;
  const form = p.form.flags.get(ref);
  if (form === undefined || now !== form.own || (form.all & MULTILINE) !== 0) return false;
  return was === (form.all | MULTILINE);
}

/**
 * The one box a fill moves: a widget the update redrew, its /Rect the form's own again, or grown from it or from the
 * base's, never moved or shrunk on any side, as fill/fit.ts grows a box within its printed cell.
 */
function fittedBox(p: Pair, ref: ObjRef, before: PdfValue, after: PdfValue): boolean {
  const [was, now] = [boxOf(before), boxOf(after)];
  const n = refOf(dictOf(keyOf(after, "AP"))?.get("N"));
  if (was === null || now === null || n === null || !newestObjects(p.next).includes(n)) return false;
  const form = p.form.boxes.get(ref) ?? was;
  return grownFrom(was, now) || grownFrom(form, now) || sameBox(form, now);
}

/** An annotation's /Rect, its corners in order; null when it is not four numbers. */
function boxOf(v: PdfValue): PdfBox | null {
  const r = (arrayOf(keyOf(v, "Rect")) ?? []).map((x) => numOf(x) ?? Number.NaN);
  if (r.length !== 4 || !r.every(Number.isFinite)) return null;
  const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = r;
  return [Math.min(x0, x1), Math.min(y0, y1), Math.max(x0, x1), Math.max(y0, y1)];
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
