// Notes brought from other copies of a PDF into it (ao bring): every note, mark, drawing and stamp a person made on a
// copy's pages, with its author, dates, colour, look, replies and review state, written as one update after the file's
// own bytes. A copy's page must be the file's page, by its size and words, for a note at a place on it to stand at the
// same words. Nothing is written until the written file is read again and holds each note as its copy does.
import { pdfRef } from "../objects/index.ts";
import { annotsIn, NOTES, type Annot, type BringFile } from "./annots.ts";
import { checkBring } from "./check.ts";
import { filledFields, otherKinds, staysWhy } from "./kinds.ts";
import { pageDiffers, type PageDiffers } from "./pages.ts";
import { byAuthor, pick, wantedOf, type Asked, type Picked, type Wanted } from "./pick.ts";
import type { NoteCount, NoteLeft, NoteSaid, NotesReport } from "./report.ts";
import { addedRefs, changesOf, copyNotes, updateOf, type Brought, type Update } from "./write.ts";

export type NotesBrought =
  | {
      readonly ok: true;
      /** The file with the notes; null when no copy has one it lacks. */
      readonly bytes: Uint8Array | null;
      readonly notes: number;
      readonly report: NotesReport;
    }
  | { readonly ok: false; readonly why: string; readonly report: NotesReport };

const saidOf = (a: Annot): NoteSaid => ({
  page: a.page + 1,
  kind: a.subtype,
  author: a.author,
  text: a.text,
  on: a.on,
});

/** A copy's picked notes as they come: those of pages that differ, signatures and layers' notes are left. */
interface Taken {
  readonly notes: readonly Annot[];
  readonly left: readonly NoteLeft[];
}

function taken(file: BringFile, copy: BringFile, k: number, picked: Picked): Taken {
  const fates = new Map<number, PageDiffers | null>();
  const fate = (page: number): PageDiffers | null => {
    const known = fates.get(page);
    if (known !== undefined) return known;
    const now = pageDiffers(file, copy, page);
    fates.set(page, now);
    return now;
  };
  const left: NoteLeft[] = [];
  const off = picked.notes.filter((n) => fate(n.page) !== null);
  for (const page of new Set(off.map((n) => n.page))) {
    const differs = fate(page);
    const notes = off.filter((n) => n.page === page && n.partOf !== "state").map(saidOf);
    if (differs !== null) left.push({ k: "page", copy: k, page: page + 1, differs, notes });
  }
  const notes = picked.notes.filter((n) => {
    if (off.includes(n)) return false;
    const why = staysWhy(copy, n);
    if (why !== null) left.push({ k: why, copy: k, note: saidOf(n) });
    return why === null;
  });
  return { notes, left };
}

/** What each author of a copy's notes brought. */
function countsOf(k: number, notes: readonly Annot[]): NoteCount[] {
  return [...new Set(notes.map((n) => n.author))].map((author) => {
    const own = notes.filter((n) => n.author === author);
    const states = own.filter((n) => n.partOf === "state");
    const replies = own.filter((n) => n.answers !== null && n.partOf === null);
    const kinds: Record<string, number> = {};
    for (const n of own)
      if (!states.includes(n) && !replies.includes(n)) kinds[n.subtype] = (kinds[n.subtype] ?? 0) + 1;
    const pages = [...new Set(own.map((n) => n.page + 1))].sort((a, b) => a - b);
    return { copy: k, author, kinds, replies: replies.length, states: states.length, pages };
  });
}

/** What the picking itself leaves to say of a copy: notes there with other words, and others' replies. */
function pickedLeft(k: number, picked: Picked, wanted: Wanted): NoteLeft[] {
  const reworded = [...picked.there].flatMap(([theirs, mine]): NoteLeft[] =>
    theirs.text === mine.text || !wanted.wants(theirs)
      ? []
      : [{ k: "reworded", copy: k, note: saidOf(theirs), file: mine.text }],
  );
  const authors = [...new Set(picked.others.map((n) => n.author))];
  const n = picked.others.length;
  return [...reworded, ...(wanted.all || n === 0 ? [] : [{ k: "replies" as const, copy: k, authors, n }])];
}

/** What was asked for that no copy holds. */
function unasked(notes: readonly Annot[], { author }: Asked, wanted: Wanted): NoteLeft[] {
  if (author !== null && !notes.some((a) => byAuthor(a, author)))
    return [{ k: "no_author", author, authors: [...new Set(notes.map((a) => a.author))] }];
  return wanted.none.map((words) => ({ k: "unasked", words }));
}

function holdsNow(annots: readonly Annot[]): NotesReport["holds"] {
  const notes = annots.filter((a) => NOTES.has(a.subtype) && a.partOf !== "state");
  return [...new Set(notes.map((a) => a.author))].map((author) => ({
    author,
    n: notes.filter((a) => a.author === author).length,
  }));
}

/** The bring as each copy adds to it. */
interface Run {
  readonly file: BringFile;
  readonly wanted: Wanted;
  readonly update: Update;
  /** The file's own annotations, and those with what the copies before brought. */
  readonly own: readonly Annot[];
  now: readonly Annot[];
  readonly brought: Brought[];
  readonly counts: NoteCount[];
  readonly there: number[];
  readonly left: NoteLeft[];
}

/** One copy's notes copied into the update, and what the receipt says of them. */
function fromCopy(run: Run, k: number, copy: BringFile, annots: readonly Annot[]): void {
  const { file, wanted, own } = run;
  if (copy.doc.encryption !== null && !copy.doc.encryption.permits.copy) {
    run.left.push({ k: "locked", copy: k });
    run.there.push(0);
    return;
  }
  const picked = pick(run.now, annots, wanted);
  const t = taken(file, copy, k, picked);
  const added = copyNotes(file, { k, file: copy, annots }, t.notes, picked.there, run.update);
  const listed = added.map((b) => ({ ...b.note, entry: pdfRef(b.ref), ref: b.ref }));
  run.brought.push(...added);
  run.now = [...run.now, ...listed];
  run.counts.push(...countsOf(k, t.notes));
  run.there.push([...picked.there.keys()].filter((n) => n.partOf !== "state" && wanted.wants(n)).length);
  run.left.push(...t.left, ...pickedLeft(k, picked, wanted));
  if (wanted.all) run.left.push(...otherKinds(k, own, annots), ...filledFields(k, file, copy));
}

/** The copies' notes brought into the file, and the receipt's data; the bytes are checked and not yet written. */
export async function bringNotes(
  file: BringFile,
  copies: readonly BringFile[],
  asked: Asked,
): Promise<NotesBrought> {
  const own = annotsIn(file);
  const theirs = copies.map(annotsIn);
  const notes = theirs.flat().filter((a) => NOTES.has(a.subtype));
  const wanted = wantedOf(notes, asked);
  const update = updateOf(file, own);
  const run: Run = { file, wanted, update, own, now: own, brought: [], counts: [], there: [], left: [] };
  for (const [k, copy] of copies.entries()) fromCopy(run, k, copy, theirs[k] ?? []);
  const { brought, counts, there } = run;
  const left = [...run.left, ...unasked(notes, asked, wanted)];
  const report = { copies: copies.map((c) => c.name), counts, there, left, holds: holdsNow(run.now) };
  if (brought.length === 0) return { ok: true, bytes: null, notes: 0, report };
  const changes = changesOf(file, update);
  const { bytes } = file.doc.append(changes);
  const why = await checkBring(file, copies, bytes, { changes, added: addedRefs(file, update) }, brought);
  if (why !== null) return { ok: false, why, report: { ...report, counts: [], holds: holdsNow(own) } };
  return { ok: true, bytes, notes: brought.length, report };
}
