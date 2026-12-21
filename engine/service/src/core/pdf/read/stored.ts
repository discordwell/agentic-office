// What a page's drawing takes in the file: the bytes of its content and of the pictures and forms its content draws,
// nested ones included, and how the pictures are stored. Of pages whose pictures are stored alike, one with less on it
// takes fewer bytes, which is known without drawing any.
import type { ObjRef } from "@agentic-office/types";
import { arrayOf, dictOf, nameOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { contentStreams, type PageNode } from "./pages.ts";
import { at, nameAt } from "./values.ts";

export interface Stored {
  readonly bytes: number;
  /** The filters its pictures are stored with, "DCTDecode"; "" for a page that draws none. */
  readonly as: string;
}

const DRAWS = /\/([^\s/<>[\](){}%]+)\s+Do\b/gu;

export function storedOf(doc: ObjectDoc, page: PageNode): Stored {
  const seen = new Set<ObjRef>();
  const filters = new Set<string>();
  let bytes = 0;
  const count = (ref: ObjRef, resources: PdfValue | null, depth: number): void => {
    const v = doc.get(ref);
    if (seen.has(ref) || v?.t !== "stream") return;
    seen.add(ref);
    bytes += v.v.raw.length;
    if (nameAt(doc, v, "Subtype") === "Image") {
      const filter = at(doc, v, "Filter");
      for (const f of arrayOf(filter) ?? [filter]) filters.add(nameOf(f) ?? "");
      return;
    }
    const xobjects = dictOf(at(doc, at(doc, v, "Resources") ?? resources, "XObject"));
    const content = xobjects === null || depth > 8 ? null : doc.decoded(ref);
    if (!(content instanceof Uint8Array)) return;
    for (const [, name = ""] of new TextDecoder("latin1").decode(content).matchAll(DRAWS)) {
      const x = xobjects?.get(name);
      if (x?.t === "ref") count(x.v, at(doc, v, "Resources") ?? resources, depth + 1);
    }
  };
  for (const s of contentStreams(doc, page)) count(s, page.resources, 0);
  return { bytes, as: [...filters].sort().join(" ") };
}
