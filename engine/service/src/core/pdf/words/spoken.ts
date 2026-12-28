// What a tagged file has read aloud in place of printed words, a structure element's /ActualText: one that says words
// which are other ones now is taken out, so that a reader is read the page's own.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, pdfDict, refOf, type ObjectChange, type ObjectDoc } from "../objects/index.ts";
import { catalogOf } from "../read/index.ts";
import { textAt } from "../read/values.ts";

const flat = (s: string): string => s.replace(/\s+/gu, " ").trim().toLowerCase();

/** `gone`: for each page changed, the words that it prints no more, and the lines that they stood in. */
export function spokenOut(doc: ObjectDoc, gone: ReadonlyMap<ObjRef, readonly { readonly line: string; readonly words: readonly string[] }[]>): ObjectChange[] {
  if (gone.size === 0 || dictOf(catalogOf(doc))?.has("StructTreeRoot") !== true) return [];
  const pageOf = (ref: ObjRef, depth = 0): ObjRef | null => {
    const d = dictOf(doc.get(ref));
    const [page, parent] = [refOf(d?.get("Pg")), refOf(d?.get("P"))];
    return page ?? (parent === null || depth > 32 ? null : pageOf(parent, depth + 1));
  };
  return doc.refs().flatMap((ref): ObjectChange[] => {
    const value = doc.get(ref);
    const d = dictOf(value);
    if (value === null || d === null || !d.has("S") || !d.has("ActualText")) return [];
    const says = flat(textAt(doc, value, "ActualText") ?? "");
    const page = pageOf(ref);
    const out = (page === null ? [] : (gone.get(page) ?? [])).some(({ line, words }) => (flat(line).includes(says) || says.includes(flat(line))) && words.some((w) => says.includes(flat(w))));
    return says !== "" && out ? [{ ref, value: pdfDict([...d].filter(([k]) => k !== "ActualText")), why: "stamp" }] : [];
  });
}
