// A fault as the checks of a save give it, which `ao check` says as a finding of its own.
/** Where a later save's checks look whether a fault it did not touch still stands, in a format whose checks see a save's own cells alone. */
export interface Watch {
  readonly kind: string;
  readonly sheet: string;
  /** The cells it is in, or the formulas that make it. */
  readonly cells: readonly string[];
  /** What stands there while the fault does: an error's cause, the formulas, a chart's title. */
  readonly found: string;
}

export interface StillFault {
  /** Stays while the fault does. */
  readonly key: string;
  /** Its place and the words there: `slide 2, title "The harvest…"`. */
  readonly at: string;
  /** What a person who opens the file sees, as the rest of a sentence that starts with the place. */
  readonly seen: string;
  /** What to write to put it right, as a sentence without its stop. */
  readonly fix: string;
  /** The worst first: 1 for what cannot be read, or reads wrong, up to 3 for what looks unfinished. */
  readonly rank: number;
  /** Whether a receipt named it. */
  readonly named: boolean;
  /** Its line in the receipt of the save that found it. */
  readonly line?: string | undefined;
  readonly watch?: Watch | undefined;
  /** Of a total that does not work out, as of a finding of ao check: its figures, and what it says beside what its rows come to. */
  readonly figures?: readonly string[] | undefined;
  readonly apart?: readonly [says: string, comes: string] | undefined;
}
