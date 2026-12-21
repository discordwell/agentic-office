// The result's catalog and form. The file the pages are written into keeps its own catalog, less what describes its
// pages as they were: the page tree, bookmarks, form and named destinations are written anew, its page labels and
// thread beads go when the pages change, its layers are then written with the other files' (layers.ts), its tags go when
// they cannot stay. A new file's catalog is only the result's.
// The form is every file's kept fields under one /AcroForm, with the first form's look and every form's fonts.
import type { ObjRef } from "@agentic-office/types";
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  pdfBool,
  pdfDict,
  pdfName,
  pdfRef,
  refOf,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { at, catalogOf, resolve, textString } from "../read/index.ts";
import { nameTree } from "../read/values.ts";
import type { Copier } from "./copy.ts";
import { formDefaults, type KeptFields } from "./fields.ts";
import { destPage, explicitDest } from "./outline.ts";

export interface FormPart {
  readonly doc: ObjectDoc;
  readonly copy: Copier;
  readonly kept: KeptFields;
}

/** A font resource dictionary with `more`'s fonts of names it lacks. */
function fontsJoined(a: PdfValue | null, more: PdfValue | null): PdfValue | null {
  const [x, y] = [dictOf(a), dictOf(more)];
  if (y === null) return a;
  if (x === null) return more;
  const out = new Map(x);
  for (const [k, v] of y) if (!out.has(k)) out.set(k, v);
  return { t: "dict", v: out };
}

/** One /AcroForm for every file's kept fields; null when none has a field. `xfa`: the file's own second layer, kept. */
export function formOf(parts: readonly FormPart[], xfa: PdfValue | null): PdfValue | null {
  const withFields = parts.filter((p) => p.kept.roots.length > 0);
  const first = withFields[0];
  if (first === undefined) return null;
  const out = new Map<string, PdfValue>();
  for (const [k, v] of formDefaults(first.doc)) if (k !== "DR") out.set(k, first.copy.value(v));
  let fonts: PdfValue | null = null;
  const dr = new Map<string, PdfValue>();
  let appearances = false;
  for (const p of withFields) {
    const own = formDefaults(p.doc);
    const res = dictOf(resolve(p.doc, own.get("DR") ?? null));
    if (res !== null) {
      fonts = fontsJoined(fonts, p.copy.value(resolve(p.doc, res.get("Font") ?? null) ?? { t: "null", v: null }));
      for (const [k, v] of res) if (k !== "Font" && !dr.has(k)) dr.set(k, p.copy.value(v));
    }
    const need = resolve(p.doc, own.get("NeedAppearances") ?? null);
    appearances ||= need?.t === "bool" && need.v;
  }
  if (fonts !== null && fonts.t === "dict") dr.set("Font", fonts);
  if (dr.size > 0) out.set("DR", { t: "dict", v: dr });
  if (appearances) out.set("NeedAppearances", pdfBool(true));
  const fields = withFields.flatMap((p) => p.kept.roots.flatMap((r) => p.copy.ref(r) ?? []));
  out.set("Fields", pdfArray(fields.map(pdfRef)));
  const order = withFields.flatMap((p) => {
    const co = arrayOf(at(p.doc, at(p.doc, catalogOf(p.doc), "AcroForm"), "CO")) ?? [];
    return co.flatMap((c) => {
      const r = refOf(c);
      return r === null || p.kept.cut.has(r) ? [] : (p.copy.ref(r) ?? []);
    });
  });
  if (order.length > 0) out.set("CO", pdfArray(order.map(pdfRef)));
  const sigFlags = dictOf(at(first.doc, catalogOf(first.doc), "AcroForm"))?.get("SigFlags");
  if (sigFlags !== undefined) out.set("SigFlags", first.copy.value(sigFlags));
  if (xfa !== null) out.set("XFA", xfa);
  return { t: "dict", v: out };
}

/** The file's named destinations that open a kept page, as one /Dests dictionary of explicit ones. */
function keptDests(
  doc: ObjectDoc,
  pages: ReadonlyMap<ObjRef, ObjRef | null>,
  copy: Copier,
): PdfValue | null {
  const catalog = catalogOf(doc);
  const old = [...(dictOf(at(doc, catalog, "Dests")) ?? new Map<string, PdfValue>())].map(
    ([key, value]) => ({ key, value: value as PdfValue | null }),
  );
  const tree = nameTree(doc, at(doc, at(doc, catalog, "Names"), "Dests"));
  const out = new Map<string, PdfValue>();
  for (const { key, value } of [...old, ...tree]) {
    const dest = explicitDest(doc, value);
    const page = destPage(dest);
    if (dest === null || page === null || (pages.get(page) ?? null) === null) continue;
    if (/^[\x21-\x7e]+$/u.test(key) && !out.has(key)) out.set(key, copy.value(dest));
  }
  return out.size === 0 ? null : { t: "dict", v: out };
}

/** /OpenAction when it opens a kept page or does something else; null when it opened a page taken out. */
function openAction(doc: ObjectDoc, pages: ReadonlyMap<ObjRef, ObjRef | null>, v: PdfValue): PdfValue | null {
  const r = resolve(doc, v);
  const dest = r?.t === "array" ? r : nameOf(at(doc, r, "S")) === "GoTo" ? explicitDest(doc, at(doc, r, "D")) : null;
  const page = destPage(dest);
  return page !== null && pages.has(page) && pages.get(page) === null ? null : v;
}

export interface OwnCatalog {
  readonly doc: ObjectDoc;
  readonly copy: Copier;
  readonly pages: ReadonlyMap<ObjRef, ObjRef | null>;
  /** The result holds the file's pages, each once, in their order. */
  readonly same: boolean;
  readonly tagged: boolean;
}

const GONE = new Set(["Pages", "Outlines", "AcroForm", "Dests", "Threads", "Perms"]);

/** The file's own catalog for the result, around the new page tree, bookmarks and form. */
export function ownCatalog(
  c: OwnCatalog,
  made: { readonly pages: ObjRef; readonly outline: ObjRef | null; readonly form: ObjRef | null },
): PdfValue {
  const catalog = dictOf(catalogOf(c.doc)) ?? new Map<string, PdfValue>();
  const out = new Map<string, PdfValue>();
  for (const [k, v] of catalog) {
    if (GONE.has(k)) continue;
    if (!c.same && (k === "PageLabels" || k === "OCProperties")) continue;
    if (!c.tagged && (k === "StructTreeRoot" || k === "MarkInfo")) continue;
    if (k === "OpenAction") {
      const kept = openAction(c.doc, c.pages, v);
      if (kept !== null) out.set(k, c.copy.value(kept));
      continue;
    }
    if (k === "Names") {
      const names = new Map(dictOf(resolve(c.doc, v)) ?? []);
      names.delete("Dests");
      if (names.size > 0) out.set(k, c.copy.value({ t: "dict", v: names }));
      continue;
    }
    out.set(k, c.copy.value(v));
  }
  out.set("Pages", pdfRef(made.pages));
  if (made.outline !== null) out.set("Outlines", pdfRef(made.outline));
  if (made.form !== null) out.set("AcroForm", pdfRef(made.form));
  const dests = keptDests(c.doc, c.pages, c.copy);
  if (dests !== null) out.set("Dests", dests);
  return { t: "dict", v: out };
}

/** A new file's catalog: its pages, bookmarks and form, in the language of the first file that names one. */
export function newCatalog(
  made: { readonly pages: ObjRef; readonly outline: ObjRef | null; readonly form: ObjRef | null },
  lang: PdfValue | null,
): PdfValue {
  return pdfDict([
    ["Type", pdfName("Catalog")],
    ["Pages", pdfRef(made.pages)],
    ...(made.outline === null ? [] : [["Outlines", pdfRef(made.outline)] as const]),
    ...(made.form === null ? [] : [["AcroForm", pdfRef(made.form)] as const]),
    ...(lang === null ? [] : [["Lang", lang] as const]),
  ]);
}

/** What a file's catalog holds that a page list cannot bring from it: its scripts and its attached files. */
export function catalogLeft(doc: ObjectDoc): { readonly scripts: boolean; readonly attachments: number } {
  const catalog = catalogOf(doc);
  const names = at(doc, catalog, "Names");
  const js = nameTree(doc, at(doc, names, "JavaScript")).length > 0;
  const open = nameOf(at(doc, at(doc, catalog, "OpenAction"), "S")) === "JavaScript";
  const aa = at(doc, catalog, "AA") !== null;
  return {
    scripts: js || open || aa,
    attachments: nameTree(doc, at(doc, names, "EmbeddedFiles")).length,
  };
}

/** The text of a /Lang, kept as its value. */
export const langOf = (doc: ObjectDoc): PdfValue | null => {
  const v = at(doc, catalogOf(doc), "Lang");
  return v?.t === "str" && textString(v.v) !== "" ? v : null;
};
