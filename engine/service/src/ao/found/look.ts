// What the faults are looked for in: the words of a file and their places.

/** A text and its place. */
export interface Placed {
  readonly at: string;
  readonly text: string;
}
/** A line of the body as a page's checks have it: its anchor and words, and for a table's row, its table. */
export interface BodyLine {
  readonly anchor: string;
  readonly words: string;
  readonly row?: { readonly table: string };
  /** A ⟦table⟧ line. */
  readonly table?: object;
}
