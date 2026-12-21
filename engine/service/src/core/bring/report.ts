// What a bring did, for its receipt: what each copy's authors brought, each thing not brought as it stood and why,
// and what the file then holds. Words are the receipt's (service/ao/bring.ts); this is the data.

import type { Placeless } from "./stands.ts";

/** A change as the receipt names it: its copy, its author, and the words it deletes and types. */
export interface ChangeSaid {
  readonly copy: number;
  readonly author: string;
  readonly deleted: string;
  readonly inserted: string;
}

export type Left =
  /** The copy changed a paragraph without tracking: the file's words and the copy's, both with tracked changes rejected. */
  | {
      readonly k: "untracked";
      readonly copy: number;
      readonly file: string;
      readonly theirs: string;
    }
  /** A paragraph the copy lacks, or one only the copy has, with no tracked change saying so. */
  | { readonly k: "only_file" | "only_copy"; readonly copy: number; readonly text: string }
  /**
   * Two copies' changes, or a copy's and the file's own pending change: see clash.ts. `noted`: the left-out change's
   * words are a comment under its author and date on the words both change.
   */
  | {
      readonly k: "same" | "beside" | "clash" | "pending" | "inside";
      readonly change: ChangeSaid;
      readonly other: ChangeSaid | null;
      readonly where: string;
      readonly noted: boolean;
    }
  /** How many of the file's pending changes, as the folder lists them, and comments the copy does not hold as it does. */
  | {
      readonly k: "lacks";
      readonly copy: number;
      readonly changes: number;
      readonly comments: number;
    }
  /** A change with something ao cannot carry across: a picture, link or container the copy added. */
  | { readonly k: "unsupported"; readonly change: ChangeSaid; readonly where: string }
  /** A tracked formatting change (w:rPrChange, w:pPrChange) to words or a paragraph the file has. */
  | { readonly k: "format"; readonly copy: number; readonly author: string; readonly where: string }
  /** Tracked changes in a part the bring does not read: a header, footer or note. */
  | { readonly k: "part"; readonly copy: number; readonly part: string; readonly count: number }
  /**
   * A comment not brought: it is another copy's same one, its thread is not brought, or it has no place in the file:
   * no mark in the copy, or one in a header, a text box, or a paragraph or a note only the copy has.
   */
  | {
      readonly k: "comment";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
      readonly why: "same" | "thread" | Placeless;
      /** The part of the copy it stands in, "" for none. */
      readonly where: string;
    }
  /** A comment brought at its place where the file has other words, `now`, than the copy, `on`. */
  | {
      readonly k: "stood";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
      readonly on: string;
      readonly now: string;
      readonly where: string;
    }
  /** A comment brought without the picture or object it holds. */
  | {
      readonly k: "pictureless";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
    }
  /** A table row a copy inserts or deletes that the bring leaves: another copy's same one, or one naming a part. */
  | {
      readonly k: "row";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
      readonly why: "same" | "unsupported";
    }
  /** A table the copy inserts whole, tracked, which the bring does not carry. */
  | { readonly k: "new_table"; readonly copy: number }
  /** A comment brought whole whose words another copy deletes, so that Word does not draw it until that is decided. */
  | { readonly k: "hidden"; readonly copy: number; readonly author: string; readonly text: string }
  /** A comment on words another copy deletes whose range now takes in the kept words `kept` beside them (widen.ts). */
  | {
      readonly k: "widened";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
      readonly kept: string;
    }
  /** Too few of the copy's paragraphs line up with the file's for it to be the same document. */
  | { readonly k: "other_document"; readonly copy: number }
  /** Words `--only` gave that no change, comment, paragraph or row of the copies holds. */
  | { readonly k: "unasked"; readonly words: string }
  /** A thing the bring's own check found it cannot write right, left out so that the rest is brought (bring.ts). */
  | { readonly k: "failed"; readonly what: Failed; readonly why: string }
  /** A change that goes with one not brought: the other half of a move, or words in a new paragraph. */
  | { readonly k: "linked"; readonly change: ChangeSaid; readonly where: string };

/** What a reviewer did that the check left out, in a reader's terms. */
export type Failed =
  /** A change to one paragraph: the paragraph as the file has it and as the copy has it with the change. */
  | {
      readonly k: "change";
      readonly change: ChangeSaid;
      readonly where: string;
      readonly before: string;
      readonly after: string;
    }
  /** A move: its words where they stood, the paragraph it goes before ("" for none), and its words there. */
  | {
      readonly k: "move";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
      readonly to: string;
      readonly after: string;
    }
  | {
      readonly k: "row";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
      readonly deleted: boolean;
    }
  | {
      readonly k: "comment";
      readonly copy: number;
      readonly author: string;
      readonly text: string;
    };

export interface Count {
  readonly copy: number;
  readonly author: string;
  readonly changes: number;
  readonly comments: number;
}

export interface BringReport {
  readonly copies: readonly string[];
  readonly counts: readonly Count[];
  readonly left: readonly Left[];
  /** The file's pending changes after, by author, and its comments. */
  readonly pending: readonly { readonly author: string; readonly n: number }[];
  readonly comments: number;
}
