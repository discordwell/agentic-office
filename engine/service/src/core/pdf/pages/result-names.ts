// The names the fields of a page list's result have, settled file by file: a root field whose name an earlier file's
// field has takes the first free number after it, and every script of its file names it so (names.ts). A script may
// read a field whose page did not come. A second copy of a form's total never finds the first copy's fields that way;
// a total that takes the place of another file's, as a page swapped for a corrected one does, reads the fields there.
import { rootIn, type Renames } from "./names.ts";

/** Why a field's name was taken: a field of `file` has it, null for the file the pages are written into; or `read` names it. */
export type TakenBy =
  | { readonly file: string | null }
  /** A field of the result whose script reads a field of that name, which did not come. */
  | { readonly read: string };

/** What the files so far have taken. */
export interface TakenNames {
  /** Root names: a field's, or one kept free of any field; each with the file whose field first had it. */
  readonly roots: Map<string, string | null>;
  /** The kept fields' full names in the result, each with the file whose field it is, null as `file` below. */
  readonly fields: Map<string, string | null>;
  /** Root names a script reads that no field has, to the fields that read them, by their names in their file. */
  readonly awaited: Map<string, string[]>;
}

export const noNames = (): TakenNames => ({ roots: new Map(), fields: new Map(), awaited: new Map() });

/** A kept field whose script reads a field of its file that did not come. */
export interface Read {
  readonly field: string;
  readonly of: string;
}

export interface FileNames {
  /** The file's name; null for the file the pages are written into. */
  readonly file: string | null;
  /** The kept root fields' names, then every root field's. */
  readonly kept: ReadonlySet<string>;
  readonly roots: ReadonlySet<string>;
  /** The kept fields' full names. */
  readonly fields: ReadonlySet<string>;
  readonly reads: readonly Read[];
}

/**
 * The file's names that the result changes, and who took each field's; `taken` grows by the file's. A name of an entry
 * to itself stays.
 */
export function renamesOf(
  file: FileNames,
  taken: TakenNames,
): { readonly renames: Renames; readonly takenBy: ReadonlyMap<string, TakenBy> } {
  const out = new Map<string, string>();
  const takenBy = new Map<string, TakenBy>();
  const free = (own: string): string => {
    let now = own;
    for (let k = 2; taken.roots.has(now) || taken.awaited.has(now); k++) now = `${own} ${k}`;
    return now;
  };
  for (const own of file.kept) {
    const readers = taken.awaited.get(own) ?? [];
    // A field an earlier file's total waits for takes its name, unless this file brings that total too.
    if (!readers.some((r) => file.fields.has(r))) taken.awaited.delete(own);
    const now = free(own);
    const read = taken.awaited.get(own)?.[0];
    if (now !== own) out.set(own, now);
    if (now !== own) takenBy.set(own, read === undefined ? { file: taken.roots.get(own) ?? null } : { read });
    taken.roots.set(now, file.file);
  }
  for (const { field, of } of file.reads) {
    const root = rootIn(of, file.roots) ?? of;
    if (!taken.fields.has(field)) {
      if (taken.fields.has(of)) out.set(of, of);
      else if (!taken.roots.has(root)) taken.awaited.set(root, [...(taken.awaited.get(root) ?? []), field]);
    } else if (!out.has(root) && !file.kept.has(root) && taken.roots.has(root)) {
      const now = free(root);
      out.set(root, now);
      taken.roots.set(now, file.file);
    }
  }
  return { renames: [...out].some(([was, now]) => was !== now) ? out : new Map(), takenBy };
}
