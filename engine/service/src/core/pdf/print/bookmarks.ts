// The bookmark of a new contents entry: beside that of the entry it is printed like, one level with it.
import type { ObjRef } from "@agentic-office/types";
import { textBytes } from "../fill/text-bytes.ts";
import { dictOf, numOf, pdfDict, pdfNum, pdfRef, pdfStr, refOf, withKey, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, catalogOf } from "../read/index.ts";
import { textAt } from "../read/values.ts";
import { destOf, destPage } from "../read/destinations.ts";
import { titled } from "./aim.ts";

export interface Bookmark {
  readonly ref: ObjRef;
  readonly title: string;
  readonly dest: PdfValue | null;
}
/** Bookmarks more than this deep are not looked at. */
const DEEP = 32;

export class Bookmarks {
  private readonly doc: ObjectDoc;
  private readonly all: Bookmark[] = [];
  /** The file's bookmarks this change writes again, and its new ones, as they are now. */
  private readonly changed = new Map<ObjRef, PdfValue>();
  private readonly made = new Map<ObjRef, (value: PdfValue) => void>();
  private readonly hold: () => { ref: ObjRef; fill: (value: PdfValue) => void };
  constructor(doc: ObjectDoc, news: { readonly hold: () => { ref: ObjRef; fill: (value: PdfValue) => void } }) {
    [this.doc, this.hold] = [doc, news.hold];
    const root = refOf(dictOf(catalogOf(doc))?.get("Outlines"));
    if (root !== null) this.read(root, new Set(), 0);
  }

  private read(parent: ObjRef, seen: Set<ObjRef>, depth: number): void {
    let ref = refOf(dictOf(this.doc.get(parent))?.get("First"));
    while (ref !== null && !seen.has(ref) && depth < DEEP) {
      seen.add(ref);
      const d = dictOf(this.doc.get(ref));
      if (d === null) return;
      this.all.push({ ref, title: textAt(this.doc, this.doc.get(ref), "Title") ?? "", dest: destOf(this.doc, d) });
      this.read(ref, seen, depth + 1);
      ref = refOf(d.get("Next"));
    }
  }

  /** The bookmark of a title, on a page where one is named. */
  of(title: string, page: ObjRef | null): Bookmark | null {
    return this.all.find((b) => titled(b.title) === titled(title) && (page === null || destPage(b.dest) === page)) ?? null;
  }

  /** Whether this change makes it. */
  isNew(b: Bookmark | undefined): boolean {
    return b !== undefined && this.made.has(b.ref);
  }

  private now(ref: ObjRef): PdfValue {
    return this.changed.get(ref) ?? this.doc.get(ref) ?? pdfDict([]);
  }
  private set(ref: ObjRef, key: string, value: PdfValue): void {
    this.changed.set(ref, withKey(this.now(ref), key, value));
  }

  /** Puts one next to `beside`, over it where `before` has it so. */
  put(title: string, dest: PdfValue, beside: Bookmark, before: boolean): Bookmark {
    const { ref, fill } = this.hold();
    const it = dictOf(this.now(beside.ref));
    const parent = refOf(it?.get("Parent"));
    if (parent === null) return beside;
    const other = refOf(it?.get(before ? "Prev" : "Next"));
    const [prev, next] = before ? [other, beside.ref] : [beside.ref, other];
    const link = (key: string, to: ObjRef | null): (readonly [string, PdfValue])[] => (to === null ? [] : [[key, pdfRef(to)]]);
    const style = ["C", "F"].flatMap((k) => (it?.get(k) === undefined ? [] : [[k, it.get(k) as PdfValue] as const]));
    const made = { ref, title, dest };
    this.made.set(ref, fill);
    this.changed.set(ref, pdfDict([["Title", pdfStr(textBytes(title))], ["Parent", pdfRef(parent)], ...link("Prev", prev), ...link("Next", next), ["Dest", dest], ...style]));
    if (prev === null) this.set(parent, "First", pdfRef(ref));
    else this.set(prev, "Next", pdfRef(ref));
    if (next === null) this.set(parent, "Last", pdfRef(ref));
    else this.set(next, "Prev", pdfRef(ref));
    this.count(parent);
    this.all.splice(this.all.findIndex((b) => b.ref === beside.ref) + (before ? 0 : 1), 0, made);
    return made;
  }

  /** The bookmarks of a line that is worded otherwise, on its page, say what it says now; those of one that is taken out go, but for one with others under it. */
  retitle(was: string, now: string, page: ObjRef): void {
    for (const b of this.all.filter((x) => was.trim() !== "" && titled(x.title) === titled(was) && destPage(x.dest) === page)) {
      if (now.trim() !== "") this.set(b.ref, "Title", pdfStr(textBytes(now)));
      else this.remove(b.ref);
    }
  }

  private remove(ref: ObjRef): void {
    const it = dictOf(this.now(ref));
    const [parent, prev, next] = ["Parent", "Prev", "Next"].map((k) => refOf(it?.get(k)));
    if (parent == null || it?.has("First") === true) return;
    const join = (at: ObjRef, key: string, to: ObjRef | null | undefined): void => {
      const d = new Map(dictOf(this.now(at)) ?? []);
      if (to == null) d.delete(key);
      else d.set(key, pdfRef(to));
      this.changed.set(at, pdfDict([...d]));
    };
    join(prev ?? parent, prev == null ? "First" : "Next", next);
    join(next ?? parent, next == null ? "Last" : "Prev", prev);
    this.count(parent, -1);
  }

  /** One more shows under each open bookmark over it, up to a closed one, which counts it alone; one fewer with `by` -1. */
  private count(parent: ObjRef, by: 1 | -1 = 1): void {
    let at: ObjRef | null = parent;
    for (let k = 0; at !== null && k < DEEP; k++) {
      const n: number = numOf(this.valueAt(at, "Count")) ?? 0;
      this.set(at, "Count", pdfNum(n < 0 ? n - by : n + by));
      if (n < 0) return;
      at = refOf(dictOf(this.now(at))?.get("Parent"));
    }
  }
  private valueAt(ref: ObjRef, key: string): PdfValue | null {
    return at(this.doc, this.now(ref), key);
  }

  /** The file's bookmarks as they are to be written; the new ones are filled in where they were held. */
  finish(): ObjectChange[] {
    for (const [ref, fill] of this.made) fill(this.changed.get(ref) ?? pdfDict([]));
    return [...this.changed].flatMap(([ref, value]) => (this.made.has(ref) ? [] : [{ ref, value, why: "stamp" as const }]));
  }
}
