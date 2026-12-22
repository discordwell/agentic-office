// What a bring holds its written file to before anything is kept: the file's own bytes stand before one update that
// holds the notes and the lists of their pages alone, every reference in it resolves, and each note reads there as
// its copy has it, its look and its popup too.
import {
  checkNamedObjects,
  checkPrefix,
  checkXref,
  openObjects,
  type ObjectChange,
  type ObjectDoc,
} from "../objects/index.ts";
import type { ObjRef } from "@agentic-office/types";
import { alike } from "../read/alike.ts";
import type { BringFile } from "./annots.ts";
import type { Brought } from "./write.ts";

/** What a note names of its own file, which the bring writes as the file's, and what it leaves out (write.ts). */
const PER_FILE: ReadonlySet<string> = new Set(["P", "Parent", "IRT", "NM", "StructParent", "A", "AA"]);

/** The first thing the written file has wrong, or null; with the file opened again. */
export async function checkBring(
  file: BringFile,
  copies: readonly BringFile[],
  bytes: Uint8Array,
  update: { readonly changes: readonly ObjectChange[]; readonly added: readonly ObjRef[] },
  brought: readonly Brought[],
): Promise<string | null> {
  const opened = await openObjects(bytes);
  if (!opened.ok) return `the written file does not open (${opened.refusal.reason})`;
  const next = opened.doc;
  for (const c of [
    checkPrefix(file.doc.bytes, bytes),
    checkNamedObjects(file.doc, next, update.changes, update.added),
    checkXref(file.doc, next),
  ])
    if (!c.ok) return c.detail;
  for (const b of brought) {
    const copy = copies[b.copy];
    const [was, now] = [
      { doc: copy?.doc ?? next, v: b.note.entry },
      { doc: next, v: { t: "ref" as const, v: b.ref } },
    ];
    if (!alike(was, now, PER_FILE))
      return `the note on page ${b.note.page + 1} "${b.note.text.slice(0, 60)}" does not read as its copy has it`;
  }
  return null;
}
