// What a document's lines leave pointing at nothing: a field whose bookmark the file lacks, and a break before a page
// or a section that holds nothing. A rendering lists them (FolderBase.pointing), and a save names those its base did
// not have, each on its line (FolderNote left_pointing).
import type { AnchorId } from "@agentic-office/types";

/**
 * contents: a table of contents whose entries point at headings the file lacks. REF, PAGEREF, NOTEREF: such a field
 * whose bookmark the file lacks. section: a section break that ends a section with nothing in it. page: a page break
 * that starts a page with nothing on it.
 */
export const POINTING_KINDS = ["contents", "REF", "PAGEREF", "NOTEREF", "section", "page"] as const;
export type PointingKind = (typeof POINTING_KINDS)[number];

/**
 * A field whose markers stand in more than one paragraph, as a table of contents outside a control: the blocks it
 * spans, in order, which a save deletes all or none of.
 */
export interface FieldSpan {
  /** The field's name, as its instruction starts: "TOC". */
  readonly field: string;
  readonly anchors: readonly AnchorId[];
}

/** One line's fault: `count` of its `of` targets are gone (a table of contents' entries); 1 of 1 for the rest. */
export interface Pointing {
  readonly anchor: AnchorId;
  readonly what: PointingKind;
  readonly count: number;
  readonly of: number;
}
