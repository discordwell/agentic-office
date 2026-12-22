// Which of a copy's notes a bring takes: those the file has not, by whom and of which words was asked, each with what
// it goes with. A reply comes with the note it answers, a note with the halves of its change and its review states; a
// note asked for by its words, with its thread.
import type { ObjRef } from "@agentic-office/types";
import { NOTES, sameNote, type Annot } from "./annots.ts";

/** Whose notes, null for anyone's, and words a note holds or marks, none for all of them. */
export interface Asked {
  readonly author: string | null;
  readonly words: readonly string[];
}

/** What was asked for, read against the copies' notes. */
export interface Wanted {
  /** Everything was asked for. */
  readonly all: boolean;
  /** The words ask for notes by what they say, so their threads come with them. */
  readonly threads: boolean;
  readonly wants: (a: Annot) => boolean;
  /** The words no note holds, marks or is signed with. */
  readonly none: readonly string[];
}

const folded = (s: string): string => s.trim().replace(/\s+/gu, " ").toLowerCase();
export const byAuthor = (a: Annot, author: string): boolean => folded(a.author) === folded(author);
const holds = (a: Annot, words: string): boolean => a.text.includes(words) || a.on.includes(words);
const named = (a: Annot, words: string): boolean => folded(a.author).includes(folded(words));

/** Words ask for the notes that hold them or mark them; words no note does, for those of an author so named. */
export function wantedOf(notes: readonly Annot[], { author, words }: Asked): Wanted {
  const said = words.filter((w) => notes.some((a) => holds(a, w)));
  const names = words.filter((w) => !said.includes(w) && notes.some((a) => named(a, w)));
  return {
    all: author === null && words.length === 0,
    threads: author === null && said.length > 0,
    wants: (a) =>
      (author === null || byAuthor(a, author)) &&
      (words.length === 0 || said.some((w) => holds(a, w)) || names.some((w) => named(a, w))),
    none: words.filter((w) => !said.includes(w) && !names.includes(w)),
  };
}

/** Each of the copy's notes the file has, with the file's: by one name first, then by words and place. */
function matched(file: readonly Annot[], notes: readonly Annot[]): Map<Annot, Annot> {
  const out = new Map<Annot, Annot>();
  const free = new Set(file.filter((a) => NOTES.has(a.subtype)));
  const pair = (fits: (mine: Annot, note: Annot) => boolean): void => {
    for (const n of notes) {
      if (out.has(n)) continue;
      const mine = [...free].find((m) => sameNote(m, n) && fits(m, n));
      if (mine === undefined) continue;
      free.delete(mine);
      out.set(n, mine);
    }
  };
  pair((m, n) => m.nm !== null && m.nm === n.nm);
  pair(() => true);
  return out;
}

export interface Picked {
  /** The notes to bring, in page order. */
  readonly notes: readonly Annot[];
  /** Each of the copy's notes the file has already, with the file's. */
  readonly there: ReadonlyMap<Annot, Annot>;
  /** Replies on notes picked that were not asked for. */
  readonly others: readonly Annot[];
}

/** `file`: the file's annotations, with those an earlier copy brought. `copy`: the copy's. */
export function pick(file: readonly Annot[], copy: readonly Annot[], wanted: Wanted): Picked {
  const notes = copy.filter((a) => NOTES.has(a.subtype));
  const there = matched(file, notes);
  const rest = notes.filter((n) => !there.has(n));
  const byRef = new Map<ObjRef, Annot>(rest.flatMap((n) => (n.ref === null ? [] : [[n.ref, n]])));
  const answered = (n: Annot): Annot | undefined =>
    n.answers === null ? undefined : byRef.get(n.answers);
  const picked = new Set(rest.filter(wanted.wants));
  for (const n of picked) {
    const up = answered(n);
    if (up !== undefined) picked.add(up);
  }
  const along = (n: Annot): boolean => n.partOf !== null || wanted.threads;
  for (let grew = true; grew; ) {
    grew = false;
    for (const n of rest) {
      const up = answered(n);
      if (picked.has(n) || up === undefined || !picked.has(up) || !along(n)) continue;
      picked.add(n);
      grew = true;
    }
  }
  const others = rest.filter((n) => {
    const up = answered(n);
    return !picked.has(n) && up !== undefined && picked.has(up);
  });
  return { notes: rest.filter((n) => picked.has(n)), there, others };
}
