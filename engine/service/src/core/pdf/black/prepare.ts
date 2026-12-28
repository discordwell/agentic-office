// A file made ready to have something taken out of it, with nothing that it shows changed: the content of a page in one
// stream, without the comments that no viewer shows; each mark an object of its own; and each page with its own list of
// what it is drawn with, where pages share one or have it from above.
import type { ObjRef } from "@agentic-office/types";
import { placedTokens } from "../fill/decode.ts";
import { dictOf, newRef, openObjects, pdfArray, pdfDict, pdfRef, pdfStream, refOf, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { catalogOf, pageTree, resolve } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import { refsIn } from "./said.ts";

/** Content without its comments: whatever stands between two tokens is blanks and comments, but after a picture's ID. */
export function uncommented(data: Uint8Array): Uint8Array {
  if (!data.includes(0x25)) return data;
  const out: Uint8Array[] = [];
  let [at, picture] = [0, false];
  const gap = (to: number): void => {
    const between = data.subarray(at, to);
    out.push(!picture && between.includes(0x25) ? new Uint8Array([0x0a]) : between);
  };
  for (const t of placedTokens(data)) {
    gap(t.at);
    out.push(data.subarray(t.at, t.end));
    [at, picture] = [t.end, t.token.t === "op" && t.token.v === "ID"];
  }
  gap(data.length);
  return joinedBytes(out);
}

function joinedBytes(parts: readonly Uint8Array[]): Uint8Array {
  const all = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    all.set(p, at);
    at += p.length;
  }
  return all;
}

const EOL = new Uint8Array([0x0a]);

export async function prepared(doc: ObjectDoc): Promise<ObjectDoc> {
  const changes: ObjectChange[] = [];
  let fresh = 0;
  const add = (value: PdfValue): PdfValue => {
    changes.push({ ref: "new", value, why: "stamp" });
    return pdfRef(newRef(doc, fresh++));
  };
  const nodes = pageTree(doc);
  for (const node of nodes) {
    const now = new Map(node.dict);
    const parts = contentStreams(doc, node).map((r) => doc.decoded(r));
    if (parts.every((p) => p instanceof Uint8Array)) {
      const clean = parts.map(uncommented);
      // A program may cut a page's content anywhere, also between an operator and what it is given.
      if (parts.length > 1 || clean.some((c, k) => c !== parts[k])) now.set("Contents", add(pdfStream([], joinedBytes(clean.flatMap((c) => [c, EOL])))));
    }
    const annots = refsIn(doc, node.dict.get("Annots"));
    if (annots.some((a) => refOf(a) === null && dictOf(a) !== null)) now.set("Annots", pdfArray(annots.map((a) => (refOf(a) === null && dictOf(a) !== null ? add(a) : a))));
    const own = dictOf(resolve(doc, node.resources));
    if (own !== null) now.set("Resources", pdfDict([...own]));
    changes.push({ ref: node.ref, value: pdfDict([...now]), why: "stamp" });
  }
  // What pages had from above they have themselves now.
  const pages = new Set(nodes.map((n) => n.ref));
  const seen = new Set<ObjRef>();
  const above = (ref: ObjRef | null): void => {
    const d = ref === null ? null : dictOf(doc.get(ref));
    if (ref === null || d === null || seen.has(ref) || pages.has(ref)) return;
    seen.add(ref);
    if (d.has("Resources")) changes.push({ ref, value: pdfDict([...d].filter(([k]) => k !== "Resources")), why: "stamp" });
    for (const k of refsIn(doc, d.get("Kids"))) above(refOf(k));
  };
  above(refOf(dictOf(catalogOf(doc))?.get("Pages")));
  const r = await openObjects(doc.append(changes).bytes);
  return r.ok ? r.doc : doc;
}
