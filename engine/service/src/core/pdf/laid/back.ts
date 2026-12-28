// A mark put back as another state of the file has it: taken out since, moved, or worded otherwise. Its annotation comes
// over whole, with its look, its popup and the marks it answers under the numbers they have here.
import type { ObjRef } from "@agentic-office/types";
import { annotsIn } from "../bring/annots.ts";
import { dictOf, pdfRef, PDF_NULL, refOf, refParts, type PdfValue } from "../objects/index.ts";
import { copier, type Written } from "../pages/copy.ts";
import { treeNodes } from "../pages/page.ts";
import { catalogOf, pageTree } from "../read/index.ts";
import type { Building, LaidOp, LaidStep } from "./build.ts";

type PutBack = LaidStep & { readonly note: Extract<LaidOp, { op: "put_back" }> };

/** What holds in its own file alone: its place in the structure tree, and what it runs. */
const LEFT = ["StructParent", "A", "AA"];

/** Why it cannot be put back; null once it is. */
export function putBack(b: Building, s: PutBack): string | null {
  const { note } = s;
  const from = b.beside.files.get(note.from);
  const page = b.model.pages.find((p) => p.key === note.page);
  if (from === undefined || page === undefined) return `the file ${note.from} is not given`;
  const all = annotsIn(from);
  const mark = all.find((a) => a.ref === note.ref);
  const value = mark === undefined ? null : dictOf(from.doc.get(note.ref));
  if (mark === undefined || value === null) return `the other file has no mark ${note.ref}`;
  const here = note.note === null ? undefined : b.model.notes.find((n) => n.anchor === note.note);
  const popup = refOf(value.get("Popup"));
  // Numbers for what comes over: the mark first where it is new.
  let k = 0;
  const next = (): ObjRef => b.next(k++);
  const self = here?.ref ?? next();
  const out = new Map<number, Written>();
  // Its pages and the marks it names, by what stands for them here.
  const pages = new Map<ObjRef, ObjRef | null>(pageTree(from.doc).map((p) => [p.ref, null]));
  const own = pageTree(from.doc)[mark.page];
  if (own !== undefined) pages.set(own.ref, page.ref);
  const byName = new Map(b.model.notes.flatMap((n) => (n.nm === null ? [] : [[n.nm, n.ref] as const])));
  const refs = new Set(b.model.notes.map((n) => n.ref));
  for (const a of all) if (a.ref !== null && a.ref !== popup) pages.set(a.ref, (a.nm === null ? undefined : byName.get(a.nm)) ?? (refs.has(a.ref) ? a.ref : null));
  pages.set(note.ref, self);
  const root = refOf(dictOf(from.doc.trailer)?.get("Root"));
  const c = copier(
    {
      doc: from.doc,
      own: false,
      pages,
      cut: new Set([...treeNodes(from.doc, dictOf(catalogOf(from.doc))?.get("Pages") ?? null), ...(root === null ? [] : [root])]),
      instead: () => null,
      entries: (d) => d,
    },
    { next },
    out,
  );
  const kept: PdfValue = { t: "dict", v: new Map([...value].filter(([key]) => !LEFT.includes(key))) };
  const now = c.value(kept);
  if (here === undefined) out.set(refParts(self).num, { ...refParts(self), value: now });
  for (const o of [...out.values()].sort((x, y) => x.num - y.num)) b.changes.push({ ref: "new", value: o.value ?? PDF_NULL, why: "note" });
  const shown = popup === null ? null : c.held(popup);
  if (here === undefined) {
    b.list(page.key, pdfRef(self), ...(shown === null ? [] : [pdfRef(shown)]));
    b.added.push({ op: s.op, ref: self, page: page.key, nm: mark.nm });
    return null;
  }
  // The one that is there gives way, its popup too, on whatever page it is.
  const old = refOf(dictOf(b.doc.get(here.ref))?.get("Popup"));
  if (old !== null) b.left.add(old);
  if (here.page !== page.key) {
    b.left.add(here.ref);
    b.list(page.key, pdfRef(here.ref));
  }
  if (shown !== null) b.list(page.key, pdfRef(shown));
  b.changes.push({ ref: here.ref, value: now, why: "relay" });
  return null;
}
