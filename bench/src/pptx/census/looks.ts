// A run's look as the census records it: the effective face, size, weight, slant and caps; the colour by its
// reference as written where it has one (two titles in tx2 agree under any colour map), else its hex; and what the
// run itself states of underline, strike, baseline and link. A fact the resolver could not compute is null, or "not
// computed" for the face.
export interface ResolvedLook {
  readonly face: string;
  readonly size: number;
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  readonly caps: "none" | "small" | "all";
  readonly color: string | null;
  /** The colour as drawn, for a reader who compares hex. */
  readonly rgb: string;
  readonly underline?: string;
  readonly strike?: string;
  readonly baseline?: number;
  readonly link?: string;
}
