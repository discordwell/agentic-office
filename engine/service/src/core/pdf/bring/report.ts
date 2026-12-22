// What a bring of notes from other copies of a PDF did, for its receipt: what each copy brought by author, what the
// file had already, each thing not brought and why, and the notes the file then holds. Words are the receipt's
// (service/ao/pdf/bring.ts); this is the data.
import type { PageDiffers } from "./pages.ts";

/** A note as the receipt names it: its page from 1, its kind, its author, its words and those it marks. */
export interface NoteSaid {
  readonly page: number;
  /** Its /Subtype. */
  readonly kind: string;
  readonly author: string;
  readonly text: string;
  readonly on: string;
}

/** What one author's notes of one copy came to. */
export interface NoteCount {
  readonly copy: number;
  readonly author: string;
  /** Each kind's count, replies and review states apart. */
  readonly kinds: Readonly<Record<string, number>>;
  readonly replies: number;
  readonly states: number;
  readonly pages: readonly number[];
}

export type NoteLeft =
  /** The copy's page is not the file's, so its notes would stand on other words. */
  | {
      readonly k: "page";
      readonly copy: number;
      readonly page: number;
      readonly differs: PageDiffers;
      readonly notes: readonly NoteSaid[];
    }
  /** The file has the note, by its name, and one of the two has other words. */
  | { readonly k: "reworded"; readonly copy: number; readonly note: NoteSaid; readonly file: string }
  /** A person's signature drawn as a stamp, or a note on a layer of the copy's. */
  | { readonly k: "signature" | "layer"; readonly copy: number; readonly note: NoteSaid }
  /** Replies others gave on notes that came, not asked for. */
  | { readonly k: "replies"; readonly copy: number; readonly authors: readonly string[]; readonly n: number }
  /** Links, or annotations of a kind no bring carries, that the file has not. */
  | {
      readonly k: "kind";
      readonly copy: number;
      readonly kind: string;
      readonly pages: readonly number[];
      readonly n: number;
    }
  /** Form fields the copy has filled in otherwise. */
  | { readonly k: "fields"; readonly copy: number; readonly names: readonly string[] }
  /** The copy's owner forbids taking its content out. */
  | { readonly k: "locked"; readonly copy: number }
  /** Words `--only` gave that no note of the copies holds or marks. */
  | { readonly k: "unasked"; readonly words: string }
  /** No note of the copies is by the author asked for; the authors they are by. */
  | { readonly k: "no_author"; readonly author: string; readonly authors: readonly string[] };

export interface NotesReport {
  readonly copies: readonly string[];
  readonly counts: readonly NoteCount[];
  /** Each copy's notes the file has already. */
  readonly there: readonly number[];
  readonly left: readonly NoteLeft[];
  /** The file's notes after, by author, replies counted and review states not. */
  readonly holds: readonly { readonly author: string; readonly n: number }[];
}
