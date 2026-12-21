// A file's form fields as a page list carries them: the field tree under /AcroForm /Fields, kept where a widget of it
// sits on a kept page, each kept field with only its kept kids. A signed signature covers its own file only, so a
// signed field goes with its widgets and is named; an unsigned one is a place to sign and comes as any field. A root
// field whose name another file of the result already has is renamed, as the receipt says.
import type { ObjRef } from "@agentic-office/types";
import {
  dictOf,
  keyOf,
  nameOf,
  pdfArray,
  pdfRef,
  pdfStr,
  refOf,
  withKey,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { at, catalogOf, resolve, textString } from "../read/index.ts";

interface Node {
  readonly ref: ObjRef;
  readonly kids: readonly ObjRef[];
  /** The full name, partial names joined by "."; "" for a node with no name above or at it. */
  readonly name: string;
  readonly own: string | null;
  readonly sig: boolean;
  readonly signed: boolean;
}

export interface FieldTree {
  readonly roots: readonly ObjRef[];
  /** The widgets of signed signature fields, which no page list carries. */
  readonly signedWidgets: ReadonlySet<ObjRef>;
  readonly signed: readonly {
    readonly field: string;
    readonly signer: string | null;
    readonly widgets: readonly ObjRef[];
  }[];
  readonly nodes: ReadonlyMap<ObjRef, Node>;
}

const textOf = (doc: ObjectDoc, v: PdfValue | null | undefined): string | null => {
  const r = resolve(doc, v);
  return r?.t === "str" ? textString(r.v) : null;
};

export function fieldTree(doc: ObjectDoc): FieldTree {
  const nodes = new Map<ObjRef, Node>();
  const signedWidgets = new Set<ObjRef>();
  const signed: FieldTree["signed"][number][] = [];
  const walk = (ref: ObjRef, above: string, ft: string | null, depth: number): void => {
    const dict = dictOf(doc.get(ref));
    if (dict === null || nodes.has(ref) || depth > 32) return;
    const own = textOf(doc, dict.get("T"));
    const name = own === null ? above : above === "" ? own : `${above}.${own}`;
    const type = nameOf(resolve(doc, dict.get("FT"))) ?? ft;
    const list = resolve(doc, dict.get("Kids"));
    const refs = list?.t === "array" ? list.v.flatMap((k) => refOf(k) ?? []) : [];
    const sig = type === "Sig";
    const value = resolve(doc, dict.get("V"));
    const isSigned = sig && value?.t === "dict";
    nodes.set(ref, { ref, kids: refs, name, own, sig, signed: isSigned });
    if (isSigned) {
      const widgets = refs.length === 0 ? [ref] : refs;
      signed.push({ field: name, signer: textOf(doc, value.v.get("Name")), widgets });
      for (const w of widgets) signedWidgets.add(w);
    }
    for (const kid of refs) walk(kid, name, type, depth + 1);
  };
  const fields = at(doc, at(doc, catalogOf(doc), "AcroForm"), "Fields");
  const roots = fields?.t === "array" ? fields.v.flatMap((f) => refOf(f) ?? []) : [];
  for (const r of roots) walk(r, "", null, 0);
  return { roots, signedWidgets, signed, nodes };
}

export interface KeptFields {
  /** The kept root fields, in the file's order. */
  readonly roots: readonly ObjRef[];
  /** Kept terminal fields: those whose kids are widgets or that are widgets themselves. */
  readonly count: number;
  /** Field nodes not kept, which read as null in the result. */
  readonly cut: ReadonlySet<ObjRef>;
  /** A kept field written with its kept kids only, or under a new name. */
  instead(doc: ObjectDoc, ref: ObjRef): PdfValue | null;
  readonly renamed: readonly { readonly was: string; readonly now: string }[];
}

/** The fields a widget of which is on a kept page; a root named as one in `taken` is renamed, and `taken` grows. */
export function keptFields(
  tree: FieldTree,
  widgets: ReadonlySet<ObjRef>,
  taken: Set<string>,
): KeptFields {
  const kept = new Map<ObjRef, boolean>();
  const isKept = (ref: ObjRef, depth: number): boolean => {
    const known = kept.get(ref);
    if (known !== undefined) return known;
    const node = tree.nodes.get(ref);
    const yes =
      node !== undefined && depth < 33 && !node.signed
        ? node.kids.length === 0
          ? widgets.has(ref)
          : node.kids.map((k) => isKept(k, depth + 1)).some((k) => k)
        : false;
    kept.set(ref, yes);
    return yes;
  };
  const roots = tree.roots.filter((r) => isKept(r, 0));
  const terminal = (n: Node): boolean =>
    n.kids.every((k) => tree.nodes.get(k)?.own === null || !tree.nodes.has(k));
  const count = [...tree.nodes.values()].filter(
    (n) => kept.get(n.ref) === true && n.own !== null && terminal(n),
  ).length;
  const renames = new Map<ObjRef, string>();
  const renamed: { was: string; now: string }[] = [];
  for (const r of roots) {
    const own = tree.nodes.get(r)?.own ?? null;
    if (own === null) continue;
    let now = own;
    for (let k = 2; taken.has(now); k++) now = `${own} ${k}`;
    if (now !== own) {
      renames.set(r, now);
      renamed.push({ was: own, now });
    }
    taken.add(now);
  }
  const cut = new Set([...tree.nodes.keys()].filter((r) => kept.get(r) !== true));
  return {
    roots,
    count,
    cut,
    renamed,
    instead(doc, ref) {
      const node = tree.nodes.get(ref);
      if (node === undefined || kept.get(ref) !== true) return null;
      let value = doc.get(ref);
      if (value === null || dictOf(value) === null) return null;
      const kids = node.kids.filter((k) => kept.get(k) === true);
      if (kids.length !== node.kids.length) value = withKey(value, "Kids", pdfArray(kids.map(pdfRef)));
      const name = renames.get(ref);
      return name === undefined ? value : withKey(value, "T", pdfStr(textBytes(name)));
    },
  };
}

/** Whether a widget belongs to the field tree at all: a widget outside it is only an annotation. */
export const inTree = (tree: FieldTree, ref: ObjRef): boolean => tree.nodes.has(ref);

/** /AcroForm's own entries a result keeps: the default look, resources and appearance flag. */
export function formDefaults(doc: ObjectDoc): ReadonlyMap<string, PdfValue> {
  const form = dictOf(at(doc, catalogOf(doc), "AcroForm"));
  const out = new Map<string, PdfValue>();
  for (const k of ["DA", "Q", "NeedAppearances", "DR"]) {
    const v = form?.get(k);
    if (v !== undefined) out.set(k, v);
  }
  return out;
}

/** Whether the file's form has a second layer (XFA). */
export const hasXfa = (doc: ObjectDoc): boolean =>
  keyOf(at(doc, catalogOf(doc), "AcroForm"), "XFA") !== null;
