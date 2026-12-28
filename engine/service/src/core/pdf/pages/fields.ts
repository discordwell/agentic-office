// A file's form fields as a page list carries them: the field tree under /AcroForm /Fields, kept where a widget of it
// sits on a kept page, each kept field with only its kept kids. A signed signature covers its own file only, so a
// signed field goes with its widgets and is named; an unsigned one is a place to sign and comes as any field. A root
// field whose name another file of the result already has is renamed (result-names.ts), as the receipt says, and so is
// its name in the file's scripts (names.ts).
import type { ObjRef } from "@agentic-office/types";
import {
  dictOf,
  keyOf,
  nameOf,
  pdfArray,
  pdfName,
  pdfRef,
  pdfStr,
  refOf,
  withKey,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { fieldScripts } from "../form/actions.ts";
import { onStatesOf } from "../form/widgets.ts";
import { at, catalogOf, resolve, textString } from "../read/index.ts";
import { keptLook, type KeptLook, type TakenLooks } from "./form-look.ts";
import { nameNow, namesIn, scriptNow, scriptsOn, type Renames } from "./names.ts";
import { renamesOf, type TakenBy, type TakenNames } from "./result-names.ts";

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
  /** The fonts its form gives them, by their names in the result; null for a file with no kept field. */
  readonly look: KeptLook | null;
  /** A kept field written with its kept kids only, under a new name, or with the look its own form gives it. */
  instead(ref: ObjRef): PdfValue | null;
  readonly renamed: readonly { readonly was: string; readonly now: string; readonly takenBy: TakenBy }[];
  /** The names the file's scripts change (result-names.ts). */
  readonly renames: Renames;
  /** The kept fields, by their names in the result, with a script that may name a renamed field in a way ao does not read. */
  readonly unread: readonly string[];
  /** The kept fields, by their names in the result, computed from fields that did not come: those names, and now. */
  readonly apart: readonly Apart[];
  /**
   * Whether a kept field computed from others is no longer: one it reads is in the result under no file's name. It is
   * written without its calculation and its place in their order, so no viewer computes it from the rest. Asked once
   * every file's fields are named.
   */
  stilled(ref: ObjRef): boolean;
}

/** A kept field computed from fields of its file that did not come: each as its script named it, and names it now. */
interface Apart {
  readonly ref: ObjRef;
  readonly field: string;
  readonly of: readonly { readonly was: string; readonly now: string }[];
}

/** The fields of the file that a script's strings name and that did not come. */
function namedGone(tree: FieldTree, here: ReadonlySet<string>): (js: string) => string[] {
  const gone = new Set([...tree.nodes.values()].map((n) => n.name).filter((n) => n !== "" && !here.has(n)));
  return (js) => [...new Set(namesIn(js).filter((n) => gone.has(n)))];
}

/** What the kept fields and their scripts are named in the result, beside what `taken` holds, which grows. */
function namesInResult(
  doc: ObjectDoc,
  tree: FieldTree,
  nodes: readonly Node[],
  { file, taken }: Pick<FormsSoFar, "file" | "taken">,
): Pick<KeptFields, "renamed" | "renames" | "unread" | "apart"> {
  const kept = new Set(nodes.map((n) => n.ref));
  const fields = new Set(nodes.map((n) => n.name));
  const own = (refs: readonly ObjRef[]): Set<string> =>
    new Set(refs.flatMap((r) => tree.nodes.get(r)?.own ?? []));
  const names = own(tree.roots.filter((r) => kept.has(r)));
  const scripts = nodes.map((n) => ({
    field: n.name,
    js: scriptsOn(doc, dictOf(doc.get(n.ref)) ?? new Map()),
  }));
  const gone = namedGone(tree, fields);
  const reads = scripts.flatMap(({ field, js }) => js.flatMap(gone).map((of) => ({ field, of })));
  const { renames, takenBy } = renamesOf({ file, kept: names, roots: own(tree.roots), fields, reads }, taken);
  const now = (name: string): string => nameNow(name, renames);
  for (const f of fields) taken.fields.set(now(f), file);
  const unread = scripts.filter(({ js }) => js.some((x) => !scriptNow(x, renames).sure));
  return {
    renamed: [...takenBy].map(([was, by]) => ({ was, now: now(was), takenBy: by })),
    renames,
    unread: [...new Set(unread.map(({ field }) => now(field)))],
    apart: nodes.flatMap((n) => {
      const of = gone(fieldScripts(doc, pdfRef(n.ref)).c ?? "").map((was) => ({ was, now: now(was) }));
      return of.length === 0 ? [] : [{ ref: n.ref, field: now(n.name), of }];
    }),
  };
}

/** A field without its calculation; its other scripts, as its format's, stay. */
function uncomputed(doc: ObjectDoc, field: PdfValue): PdfValue {
  const more = new Map(dictOf(at(doc, field, "AA")) ?? []);
  more.delete("C");
  return withKey(field, "AA", more.size === 0 ? null : { t: "dict", v: more });
}

/** What the forms before a file's have taken, which grows by the file's, and the file's name, null for the one written into. */
export interface FormsSoFar {
  readonly file: string | null;
  readonly taken: TakenNames;
  readonly looks: TakenLooks;
}

/** The fields a widget of which is on a kept page, named and looking as they can beside the forms before. */
export function keptFields(
  doc: ObjectDoc,
  tree: FieldTree,
  widgets: ReadonlySet<ObjRef>,
  before: FormsSoFar,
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
  const nodes = [...tree.nodes.values()].filter((n) => kept.get(n.ref) === true);
  const count = nodes.filter((n) => n.own !== null && terminal(n)).length;
  const names = namesInResult(doc, tree, nodes, before);
  const cut = new Set([...tree.nodes.keys()].filter((r) => kept.get(r) !== true));
  const look = roots.length === 0 ? null : keptLook(doc, before.looks);
  const stilled = (ref: ObjRef): boolean =>
    names.apart.some((a) => a.ref === ref && a.of.some((n) => !before.taken.fields.has(n.now)));
  return {
    roots,
    count,
    cut,
    look,
    ...names,
    stilled,
    instead(ref) {
      const node = tree.nodes.get(ref);
      if (node === undefined || kept.get(ref) !== true) return null;
      let value = doc.get(ref);
      if (value === null || dictOf(value) === null) return null;
      const kids = node.kids.filter((k) => kept.get(k) === true);
      if (kids.length !== node.kids.length) {
        value = withKey(value, "Kids", pdfArray(kids.map(pdfRef)));
        // A choice whose button went with its page is chosen no more.
        const chosen = nameOf(keyOf(value, "V"));
        if (chosen !== null && chosen !== "Off" && !kids.some((k) => onStatesOf(doc, k).includes(chosen))) value = withKey(value, "V", pdfName("Off"));
      }
      if (stilled(ref)) value = uncomputed(doc, value);
      const root = roots.includes(ref);
      value = look?.instead(value, root) ?? value;
      const name = root ? names.renames.get(node.own ?? "") : undefined;
      return name === undefined ? value : withKey(value, "T", pdfStr(textBytes(name)));
    },
  };
}

/** Whether a widget belongs to the field tree at all: a widget outside it is only an annotation. */
export const inTree = (tree: FieldTree, ref: ObjRef | null): boolean =>
  ref !== null && tree.nodes.has(ref);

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
