// The notes a bring takes, written into the file as one update: each note's own object from its copy, with its popup,
// its appearance and whatever else it reaches, under new numbers, listed on the same page after what is there. What a
// note names of its copy reads as the file's: its page, the note it answers where the file has that one. Nothing else
// of a copy comes: no other annotation, no page, no structure tree, and no action a note runs.
import type { ObjRef } from "@agentic-office/types";
import { annotsChange } from "../notes/page-annots.ts";
import {
  dictOf,
  objRef,
  PDF_NULL,
  pdfRef,
  pdfStr,
  refOf,
  refParts,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { copier, numbersFrom, type Copier, type Numbers, type Written } from "../pages/copy.ts";
import { treeNodes } from "../pages/page.ts";
import { catalogOf, OURS, pageTree, resolve } from "../read/index.ts";
import type { Annot, BringFile } from "./annots.ts";

/** A note's keys that hold only in its copy: its place in the copy's structure tree, and what it runs. */
const LEFT_KEYS = ["StructParent", "A", "AA"];

/** One note brought: from which copy, as it is there, and its reference in the file. */
export interface Brought {
  readonly copy: number;
  readonly note: Annot;
  readonly ref: ObjRef;
}

/** The update as the copies add to it. */
export interface Update {
  readonly numbers: Numbers;
  readonly out: Map<number, Written>;
  /** Each page's new entries, by its index. */
  readonly listed: Map<number, PdfValue[]>;
  /** The names its pages' notes have, by the page's index. */
  readonly names: Map<number, Set<string>>;
}

export function updateOf(file: BringFile, annots: readonly Annot[]): Update {
  const names = new Map<number, Set<string>>();
  for (const a of annots) if (a.nm !== null) names.set(a.page, (names.get(a.page) ?? new Set()).add(a.nm));
  return { numbers: numbersFrom(file.doc.xref.size), out: new Map(), listed: new Map(), names };
}

/**
 * A name no note of the page has (/NM is its page's alone, ISO 32000-1 12.5.2): the note's own, else that name counted
 * up, a note of ours before what its name says it is on.
 */
function freeName(nm: string, taken: ReadonlySet<string>): string {
  const ours = nm.startsWith(OURS) ? /^(.*?-op\d+)(.*)$/su.exec(nm) : null;
  const [head, tail] = ours === null ? [nm, ""] : [ours[1] ?? nm, ours[2] ?? ""];
  let name = nm;
  for (let k = 2; taken.has(name); k++) name = `${head}.${k}${tail}`;
  return name;
}

/** The note's dictionary as the file takes it. */
function noteValue(doc: ObjectDoc, note: Annot, u: Update): PdfValue {
  const next = new Map(dictOf(resolve(doc, note.entry)) ?? []);
  for (const k of LEFT_KEYS) next.delete(k);
  if (note.nm !== null) {
    const taken = u.names.get(note.page) ?? new Set<string>();
    const name = freeName(note.nm, taken);
    u.names.set(note.page, taken.add(name));
    if (name !== note.nm) next.set("NM", pdfStr(textBytes(name)));
  }
  return { t: "dict", v: next };
}

const popupOf = (doc: ObjectDoc, note: Annot): ObjRef | null =>
  refOf(dictOf(resolve(doc, note.entry))?.get("Popup"));

/** Every object of the copy that is not a note brought or a part of one: its other annotations, page tree and catalog. */
function cutOf(copy: BringFile, all: readonly Annot[], notes: readonly Annot[]): Set<ObjRef> {
  const kept = new Set(notes.flatMap((n) => [n.ref, popupOf(copy.doc, n)]));
  const catalog = catalogOf(copy.doc);
  const root = refOf(dictOf(copy.doc.trailer)?.get("Root"));
  return new Set([
    ...treeNodes(copy.doc, dictOf(catalog)?.get("Pages") ?? null),
    ...(root === null ? [] : [root]),
    ...all.flatMap((a) => (a.ref === null || kept.has(a.ref) ? [] : [a.ref])),
  ]);
}

/** A note written straight into its page gets an object of its own. */
function ownObject(value: PdfValue, copy: Copier, u: Update): ObjRef {
  const ref = u.numbers.next();
  const { num, gen } = refParts(ref);
  u.out.set(num, { num, gen, value: PDF_NULL });
  u.out.set(num, { num, gen, value: copy.value(value) });
  return ref;
}

/** Copies the notes of one copy into the update. `there`: the copy's notes the file has, each with the file's. */
export function copyNotes(
  file: BringFile,
  copy: { readonly k: number; readonly file: BringFile; readonly annots: readonly Annot[] },
  notes: readonly Annot[],
  there: ReadonlyMap<Annot, Annot>,
  u: Update,
): Brought[] {
  const { doc } = copy.file;
  const own = pageTree(file.doc);
  const pages = new Map<ObjRef, ObjRef | null>(
    pageTree(doc).map((p, i) => [p.ref, own[i]?.ref ?? null]),
  );
  for (const [theirs, mine] of there) if (theirs.ref !== null) pages.set(theirs.ref, mine.ref);
  const values = new Map(notes.map((n) => [n, noteValue(doc, n, u)]));
  const byRef = new Map(notes.flatMap((n) => (n.ref === null ? [] : [[n.ref, values.get(n)]])));
  const c = copier(
    {
      doc,
      own: false,
      pages,
      cut: cutOf(copy.file, copy.annots, notes),
      instead: (ref) => byRef.get(ref) ?? null,
      entries: (d) => d,
    },
    u.numbers,
    u.out,
  );
  const listedThere = new Set(copy.annots.map((a) => a.ref));
  return notes.flatMap((note): Brought[] => {
    const ref =
      note.ref === null ? ownObject(values.get(note) ?? PDF_NULL, c, u) : c.ref(note.ref);
    if (ref === null) return [];
    const popup = popupOf(doc, note);
    const shown = popup === null || !listedThere.has(popup) ? null : c.held(popup);
    const list = u.listed.get(note.page) ?? [];
    u.listed.set(note.page, [...list, pdfRef(ref), ...(shown === null ? [] : [pdfRef(shown)])]);
    return [{ copy: copy.k, note, ref }];
  });
}

/** The update's changes: every new object in the order of its number, then each page's list. */
export function changesOf(file: BringFile, u: Update): ObjectChange[] {
  const size = file.doc.xref.size;
  const made = [...u.out.values()].sort((a, b) => a.num - b.num);
  if (made.some((o, k) => o.num !== size + k)) throw new Error("the notes' objects are not numbered in a row");
  const pages = pageTree(file.doc);
  return [
    ...made.map((o) => ({ ref: "new" as const, value: o.value, why: "note" as const })),
    ...[...u.listed].flatMap(([i, added]) => {
      const page = pages[i];
      const change = page === undefined ? null : annotsChange(file.doc, page, new Set(), added.map((value) => ({ value })));
      return change === null ? [] : [change];
    }),
  ];
}

/** The references the update's new objects take. */
export const addedRefs = (file: BringFile, u: Update): ObjRef[] =>
  [...u.out.keys()].sort((a, b) => a - b).map((num) => objRef(num, 0));
