// Notes and attached files taken off a PDF that stand in the file still: a program that takes a note out of a page's
// list, or a file out of the list of attached ones, leaves the thing itself, which no viewer shows, until a save that
// writes only what is in use.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, refOf, refParts, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { at, catalogOf, nameTree, resolve, textString } from "../../core/pdf/read/index.ts";
import type { PdfRead } from "./pdf-things.ts";

interface Kept {
  readonly words: string;
  /** The objects of the new file that hold it. */
  readonly objects: readonly ObjRef[];
}

/** Those of `gone` that nothing new came in the place of: a note written anew, a newer file attached. */
const unreplaced = (gone: readonly string[], fresh: number): readonly string[] => (gone.length > fresh ? gone : []);

const without = (had: readonly string[], has: readonly string[]): readonly string[] => {
  const [old, now] = [new Set(had), new Set(has)];
  return unreplaced([...old].filter((t) => !now.has(t)), [...now].filter((t) => !old.has(t)).length);
};

/** The words of the notes that the file shows no more and holds. */
export function notesLeft(was: PdfRead, now: PdfRead): Kept[] {
  const texts = (r: PdfRead): string[] => r.model.notes.flatMap((n) => (n.text === null || n.text.trim() === "" ? [] : [n.text]));
  const gone = without(texts(was), texts(now));
  if (gone.length === 0) return [];
  const held = Map.groupBy(now.doc.refs(), (ref) => {
    const text = dictOf(now.doc.get(ref))?.get("Contents");
    return text?.t === "str" ? textString(text.v) : "";
  });
  return gone.flatMap((words) => (held.has(words) ? [{ words, objects: held.get(words) ?? [] }] : []));
}

/** Each attached file's data as the file stores it, by its name: those of the file's own list, and those of a note. */
function filesOf(doc: ObjectDoc): Map<string, Uint8Array> {
  const listed = nameTree(doc, at(doc, at(doc, catalogOf(doc), "Names"), "EmbeddedFiles")).map((e) => e.value);
  const noted = doc.refs().flatMap((ref) => dictOf(doc.get(ref))?.get("FS") ?? []);
  return new Map([...listed, ...noted].flatMap((value) => {
    const spec = resolve(doc, value);
    const [name, held] = [at(doc, spec, "UF") ?? at(doc, spec, "F"), dictOf(at(doc, spec, "EF"))];
    const data = refOf(held?.get("F") ?? held?.get("UF"));
    return name?.t !== "str" || data === null ? [] : [[textString(name.v), doc.raw(data)] as const];
  }));
}

/** The attached files that the file lists no more and holds. */
export function filesLeft(was: PdfRead, now: PdfRead): Kept[] {
  const names = (r: PdfRead): string[] => r.model.attachments.map((a) => a.name);
  const gone = without(names(was), names(now));
  if (gone.length === 0) return [];
  const files = filesOf(was.doc);
  const streams = now.doc.refs().filter((ref) => now.doc.get(ref)?.t === "stream");
  return gone.flatMap((words) => {
    const data = files.get(words);
    const objects = data === undefined || data.length === 0 ? [] : streams.filter((ref) => Buffer.from(now.doc.raw(ref)).equals(data));
    return objects.length === 0 ? [] : [{ words, objects }];
  });
}

/** The numbers of these objects that the file still leads to, which a save of what is in use keeps. */
export const ledTo = (kept: readonly Kept[], used: ReadonlySet<ObjRef>): number[] =>
  kept.flatMap((k) => k.objects.filter((o) => used.has(o)).map((o) => refParts(o).num)).toSorted((a, b) => a - b);
