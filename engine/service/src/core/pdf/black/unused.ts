// What a file still holds and nothing of it draws, once something was taken out: pictures, forms and typefaces' letters
// that a list names and no content does, pages that stand in no page tree. What went must not be found there.
import type { ObjRef } from "@agentic-office/types";
import { placedTokens } from "../fill/decode.ts";
import { toUnicodeMap } from "../fill/tounicode.ts";
import { nameRead, walkContent } from "../content/walk.ts";
import { arrayOf, dictOf, nameOf, numOf, openObjects, pdfDict, pdfStream, PDF_NULL, refOf, type ObjectChange, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { reachable } from "../notes/history.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { catalogOf, pageTree, resolve } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import { looseOut } from "./quiet.ts";
import { at } from "../read/values.ts";

/** The lists of a content's resources, by the operators that name something of each. */
const NAMED: Readonly<Record<string, readonly string[]>> = {
  XObject: ["Do"],
  Pattern: ["scn", "SCN"],
  Shading: ["sh"],
  Properties: ["BDC", "DP"],
  ExtGState: ["gs"],
};

type Names = Map<string, Set<string>>;

function namesIn(data: Uint8Array, into: Names): void {
  const ts = placedTokens(data);
  ts.forEach((t, k) => {
    const name = ts[k - 1]?.token;
    if (t.token.t !== "op" || name?.t !== "name") return;
    const op = t.token.v;
    for (const [list, ops] of Object.entries(NAMED)) if (ops.includes(op)) into.set(list, (into.get(list) ?? new Set()).add(nameRead(name.v)));
  });
}

/** A resources dictionary without what the content does not name; null where it names it all. */
function less(doc: ObjectDoc, resources: PdfDict, used: Names | null): PdfDict | null {
  if (used === null) return null;
  const next = new Map(resources);
  let any = false;
  for (const list of Object.keys(NAMED)) {
    const held = dictOf(resolve(doc, resources.get(list)));
    if (held === null) continue;
    const kept = [...held].filter(([k]) => used.get(list)?.has(k) === true);
    if (kept.length === held.size) continue;
    any = true;
    next.set(list, pdfDict(kept));
  }
  return any ? next : null;
}

/** The letters of a typeface by their codes, as its /ToUnicode has them. */
export function lettersOfFace(doc: ObjectDoc, face: ObjRef): Map<number, string> {
  const value = doc.get(face);
  return toUnicodeMap(doc, dictOf(value)?.get("ToUnicode") ?? null, nameOf(at(doc, value, "Subtype")) === "Type0" ? 2 : 1);
}

/** That table for some of the codes, in the order of the letters: many programs number them as a file first uses them, and so spell its first words. */
function tableOf(letters: ReadonlyMap<number, string>, wide: boolean): PdfValue {
  const hex = (n: number, digits: number): string => n.toString(16).toUpperCase().padStart(digits, "0");
  const code = (n: number): string => `<${hex(n, wide ? 4 : 2)}>`;
  const text = (t: string): string => `<${Array.from({ length: t.length }, (_, i) => hex(t.charCodeAt(i), 4)).join("")}>`;
  const rows = [...letters].sort(([a, s], [b, t]) => (s < t ? -1 : s > t ? 1 : a - b)).map(([c, t]) => `${code(c)} ${text(t)}`);
  const parts = Array.from({ length: Math.ceil(rows.length / 100) }, (_, i) => rows.slice(100 * i, 100 * i + 100)).map((some) => `${some.length} beginbfchar\n${some.join("\n")}\nendbfchar`);
  const space = wide ? "<0000> <FFFF>" : "<00> <FF>";
  return pdfStream([], latin1Bytes(["/CIDInit /ProcSet findresource begin", "12 dict begin", "begincmap", "/CMapName /Letters def", "/CMapType 2 def", `1 begincodespacerange\n${space}\nendcodespacerange`, ...parts, "endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end"].join("\n")));
}

/**
 * `faces`: Type 3 typefaces of which letters went, whose drawings of letters that nobody shows any more go too; `tables`:
 * typefaces of which letters went, whose tables of letters lose those.
 */
export async function unusedOut(doc: ObjectDoc, faces: ReadonlySet<ObjRef>, tables: ReadonlySet<ObjRef>): Promise<ObjectDoc> {
  const now = new Map<ObjRef, PdfValue>();
  const nodes = pageTree(doc);
  const pages = new Set(nodes.map((n) => n.ref));
  const decoded = (ref: ObjRef): Uint8Array | null => {
    const d = doc.get(ref)?.t === "stream" ? doc.decoded(ref) : null;
    return d instanceof Uint8Array ? d : null;
  };
  /** What a content names, with the forms it draws that have no list of their own. */
  const usedBy = (streams: readonly ObjRef[], resources: PdfDict | null, into: Names, seen: Set<ObjRef>): Names | null => {
    for (const ref of streams) {
      const data = decoded(ref);
      // Of a content that cannot be read nobody knows what it draws.
      if (data === null) return null;
      namesIn(data, into);
    }
    // Letters that are drawings of their own may draw by the names of the page.
    for (const face of (dictOf(resolve(doc, resources?.get("Font"))) ?? new Map<string, PdfValue>()).values()) {
      const procs = dictOf(at(doc, face, "CharProcs"));
      if (procs === null || dictOf(resolve(doc, face))?.has("Resources") === true || seen.has(refOf(face) ?? ("" as ObjRef))) continue;
      seen.add(refOf(face) ?? ("" as ObjRef));
      if (usedBy([...procs.values()].flatMap((p) => refOf(p) ?? []), resources, into, seen) === null) return null;
    }
    const forms = dictOf(resolve(doc, resources?.get("XObject")));
    for (const name of [...(into.get("XObject") ?? [])]) {
      const ref = refOf(forms?.get(name));
      if (ref === null || seen.has(ref) || nameOf(at(doc, { t: "ref", v: ref }, "Subtype")) !== "Form" || dictOf(doc.get(ref))?.has("Resources") === true) continue;
      seen.add(ref);
      if (usedBy([ref], resources, into, seen) === null) return null;
    }
    return into;
  };
  for (const node of nodes) {
    const own = dictOf(resolve(doc, node.resources));
    const left = own === null ? null : less(doc, own, usedBy(contentStreams(doc, node), own, new Map(), new Set()));
    if (left !== null) now.set(node.ref, pdfDict([...new Map([...node.dict, ["Resources", pdfDict([...left])]])]));
  }
  for (const ref of reachable(doc)) {
    const value = doc.get(ref);
    const d = dictOf(value);
    if (value === null || d === null) continue;
    // A page in no page tree, which a bookmark or a link may still name.
    if (nameOf(d.get("Type")) === "Page" && !pages.has(ref)) now.set(ref, PDF_NULL);
    else if (value.t === "stream" && d.has("Resources") && (nameOf(d.get("Subtype")) === "Form" || d.has("PatternType"))) {
      const own = dictOf(resolve(doc, d.get("Resources")));
      const left = own === null ? null : less(doc, own, usedBy([ref], own, new Map(), new Set()));
      if (left !== null) now.set(ref, { t: "stream", v: { dict: new Map([...d, ["Resources", pdfDict([...left])]]), raw: value.v.raw } });
    }
  }
  const shown = faces.size + tables.size === 0 ? new Map<ObjRef, Set<number>>() : codesShown(doc);
  // A form's own typefaces are there for what somebody fills in.
  const formOwn = new Set([...(dictOf(at(doc, at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR"), "Font"))?.values() ?? [])].flatMap((v) => refOf(v) ?? []));
  const shared = new Map<ObjRef, ObjRef[]>();
  const wanted = new Set([...tables].flatMap((face) => refOf(dictOf(doc.get(face))?.get("ToUnicode")) ?? []));
  for (const ref of wanted.size === 0 ? [] : reachable(doc)) {
    const table = refOf(dictOf(doc.get(ref))?.get("ToUnicode"));
    if (table !== null && wanted.has(table)) shared.set(table, [...(shared.get(table) ?? []), ref]);
  }
  // Typefaces may have one table between them.
  for (const [table, all] of shared) {
    const letters = new Map(all.flatMap((face) => [...lettersOfFace(doc, face)]));
    const used = new Set(all.flatMap((face) => [...(formOwn.has(face) ? letters.keys() : (shown.get(face) ?? []))]));
    if (letters.size > 0) now.set(table, tableOf(new Map([...letters].filter(([c]) => used.has(c))), all.some((face) => nameOf(at(doc, doc.get(face), "Subtype")) === "Type0")));
  }
  for (const face of faces) {
    const d = dictOf(doc.get(face));
    const procs = dictOf(resolve(doc, d?.get("CharProcs")));
    const codes = shown.get(face) ?? new Set();
    if (d === null || procs === null) continue;
    const names = namesOf(doc, d);
    const used = new Set([...codes].flatMap((c) => names.get(c) ?? []));
    now.set(face, pdfDict([...new Map([...d, ["CharProcs", pdfDict([...procs].filter(([k]) => used.has(k)))]])]));
  }
  const changes = [...now].map(([ref, value]): ObjectChange => ({ ref, value, why: "stamp" }));
  const r = changes.length === 0 ? null : await openObjects(doc.append(changes).bytes);
  const pruned = r?.ok === true ? r.doc : doc;
  const loose = [...looseOut(pruned)].map(([ref, value]): ObjectChange => ({ ref, value, why: "stamp" }));
  const last = loose.length === 0 ? null : await openObjects(pruned.append(loose).bytes);
  return last?.ok === true ? last.doc : pruned;
}

/** The codes that are shown in each typeface, by all that the file draws. */
function codesShown(doc: ObjectDoc): Map<ObjRef, Set<number>> {
  const out = new Map<ObjRef, Set<number>>();
  const walk = (data: readonly unknown[], resources: PdfValue | null): void =>
    walkContent(doc, data, resources, {
      paint: () => undefined,
      enters: () => true,
      mark: () => undefined,
      show: (s) => {
        const ref = refOf(s.state.font?.entry);
        if (ref !== null) out.set(ref, new Set([...(out.get(ref) ?? []), ...s.glyphs.map((g) => g.code)]));
      },
    });
  for (const node of pageTree(doc)) walk(contentStreams(doc, node).map((r) => doc.decoded(r)), node.resources);
  for (const ref of reachable(doc)) {
    const v = doc.get(ref);
    if (v?.t === "stream" && (nameOf(v.v.dict.get("Subtype")) === "Form" || v.v.dict.has("PatternType"))) walk([doc.decoded(ref)], at(doc, v, "Resources"));
  }
  return out;
}

/** The names of a typeface's letters by their codes, as its /Differences give them. */
function namesOf(doc: ObjectDoc, face: PdfDict): Map<number, string> {
  const out = new Map<number, string>();
  let code = 0;
  for (const v of arrayOf(at(doc, resolve(doc, face.get("Encoding")), "Differences")) ?? []) {
    const n = numOf(v);
    if (n !== null) code = n;
    else if (v.t === "name") out.set(code++, v.v);
  }
  return out;
}
