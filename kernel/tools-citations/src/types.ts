// The one citation grammar.

/** The citable id of one anchor in one session: "S1", "S2", ... in append order. Never "S0", never a leading zero. */
export type Handle = `S${number}`;

/** A half-open range of UTF-16 code-unit offsets into the text, the unit JavaScript strings index by. */
export interface TextRange {
  readonly start: number;
  readonly end: number;
}

/**
 * One marker: `[^S7]`, `[^S7,S9]`, or `[^S7 "exact words"]`.
 * `offset` is the index of its `[`, and `end` the index after its `]`.
 */
export interface Marker {
  readonly offset: number;
  readonly end: number;
  /** In the order written. A handle written twice in one marker appears once. */
  readonly handles: readonly Handle[];
  /**
   * The exact words the marker asserts are in its one anchor: its own quoted text, or the quotation in the
   * answer's prose that the marker follows. Null when there is none, and always null with several handles.
   */
  readonly pinQuote: string | null;
  /** Where the pin quote's words sit in the text, so a check can point at them. Null with no pin quote. */
  readonly pinRange: TextRange | null;
  /** Empty when nothing precedes it. */
  readonly span: TextRange;
}

/** A handle a marker names, and whether the session holds an anchor with it. A failed pointer is not text. */
export interface Pointer {
  readonly handle: Handle;
  readonly resolved: boolean;
}

export interface ResolvedMarker {
  readonly marker: Marker;
  readonly pointers: readonly Pointer[];
}
