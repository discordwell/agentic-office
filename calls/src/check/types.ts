// What a program gets of `check`: what a file still holds that a person would want to know before it leaves the house, as
// data and without advice, and, held against the file as it was, what a change lost or broke.
import type { CallOptions, Format, Hint, Note, Reason } from "../types.ts";

interface HeldBase {
  /** How many of it there are: tracked changes of one author, rows of one run. */
  readonly count: number;
  /** The lines it stands on, as `read` names them, in the file's order; none for what stands on no line. */
  readonly lines: readonly string[];
  /** Of a PDF: the pages it stands on, from 1. */
  readonly pages?: readonly number[];
  /** The same in a sentence, for a person or a model. */
  readonly said: string;
}

/** One thing that a file holds beside what a reader sees of it, or that is still open in it. */
export type Held =
  /** The tracked changes of one author that nobody has decided yet. */
  | (HeldBase & { readonly kind: "tracked"; readonly author: string })
  /** A comment with its answers, or a note on a cell or a page. `settled`: somebody marked it as done. */
  | (HeldBase & {
      readonly kind: "comment";
      readonly author: string;
      /** As the file has it, "2027-05-04T09:00:00Z"; "" where it has none. */
      readonly date: string;
      readonly text: string;
      readonly settled: boolean;
      readonly answers: readonly { readonly author: string; readonly date: string; readonly text: string }[];
    })
  /**
   * A place to fill in that nobody has filled, by its name: a field that shows its hint or nothing, a merge field, or a
   * mark that people type. `mark` is it as it stands: "[Client]", "«Client»", "……". `sure` is false for words between
   * « and » that may as well be a quotation: "«The sum»".
   */
  | (HeldBase & { readonly kind: "open_place"; readonly name: string; readonly place: PlaceKind; readonly mark: string; readonly sure: boolean })
  /** What does not show: `text` is its words, or the name of a sheet. `notes`: a slide's, for its speaker. `cells`: "5:7", "C:C". */
  | (HeldBase & {
      readonly kind: "hidden";
      readonly what: "words" | "sheet" | "rows" | "columns" | "slide" | "notes" | "shape" | "layer";
      readonly text: string;
      readonly cells?: string;
    })
  /** What shows only when somebody points at something, clicks it or has it read out, as a line's `hints` have it. */
  | (HeldBase & Hint & { readonly kind: "hint" })
  /** A person or a firm that the file names outside its text. */
  | (HeldBase & {
      readonly kind: "name";
      readonly name: string;
      /** "person": in a list of the people who once commented or changed something. */
      readonly as: "author" | "last_saved_by" | "manager" | "company" | "person";
    })
  /** Words about the file that a reader finds in its properties, or a macro in its variables: its title, a matter's number. */
  | (HeldBase & { readonly kind: "property"; readonly name: string; readonly value: string })
  /** A place on somebody's disk or in their network that the file names; its template, wherever that is. */
  | (HeldBase & {
      readonly kind: "path";
      readonly path: string;
      readonly as: "link" | "picture" | "template" | "data" | "workbook" | "folder" | "other";
    })
  /**
   * What the file's bytes hold and no page shows: words or a picture that somebody took out, the part of a picture that
   * was cut off, a picture of the first page as it was, the other sheets of the workbook behind a chart. `in` says where.
   */
  | (HeldBase & { readonly kind: "left_in_file"; readonly text: string; readonly in: string })
  /** A whole file inside it, as a workbook behind a table: what that one holds is not told here. `file`: its part's name. */
  | (HeldBase & { readonly kind: "embedded"; readonly file: string })
  /** Programs of its own, which run when somebody allows them. */
  | (HeldBase & { readonly kind: "macros" })
  /** A digital signature, which holds for these very bytes. */
  | (HeldBase & { readonly kind: "signature" });

export type HeldKind = Held["kind"];
/** What a place to fill in is: a content control or older form field, a merge field, or a mark typed as words. */
export type PlaceKind = "field" | "merge" | "typed";

/** What a rule of ao finds in a file held against the file as it was, or in a deck also by itself: how its boxes stand. */
export interface Found extends Reason {
  /** The line it is about, as `read` names it, or in a workbook the first of its cells; null for the whole file, or where it is of no one line. */
  readonly line: string | null;
}

export interface CheckOptions extends CallOptions {
  /** The file as it was. With it `found` says what was lost, broken or left behind since. */
  readonly against?: Uint8Array;
  /** How long the formulas of a workbook may take to be worked out with `against`: 20 s where it is left out. */
  readonly limitMs?: number;
}

export interface Checked {
  readonly ok: true;
  readonly format: Format;
  readonly holds: readonly Held[];
  /**
   * With `against`, what a change since then lost, broke or left behind, the worst first. Of a deck last, and without
   * `against` alone, what is wrong with how its boxes stand on the slides: "words_over", "box_covers", "off_slide". Of any
   * other file empty where no `against` was given.
   */
  readonly found: readonly Found[];
  /** What was not looked at, and why: nothing is passed over in silence. */
  readonly notes: readonly Note[];
}
