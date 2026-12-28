// A section's page setup and set_section, apart from ops.ts for its size.
import type { AnchorId } from "./ids.ts";

/** How a section starts after the one before it: Word's section break types (ECMA-376 17.6.22). */
export type SectionStart = "nextPage" | "continuous" | "evenPage" | "oddPage";
/** A section's page, Word's Layout > Page Setup. A field left out stays as it is. */
export interface PageLayout {
  /** Turns the pages: width and height swap and the margins turn with the paper, as Word's orientation change does. */
  readonly orientation?: "portrait" | "landscape";
  /** The paper's two sides in points, in either order: the page lies them in its orientation (A4 is 595.3 by 841.9). */
  readonly paper?: readonly [number, number];
  readonly margins?: {
    readonly top?: number;
    readonly right?: number;
    readonly bottom?: number;
    readonly left?: number;
  };
  /** Text columns, 1 to 16 (Word's Layout > Columns). */
  readonly columns?: number;
}
/** Which of a section's headers and footers: true for both. */
export type HeadersAndFooters = true | "header" | "footer";
/** A section's page and whose headers and footers it shows. A field left out stays as it is. */
export interface PageSetup extends PageLayout {
  /** The section shows the section before's headers, footers, or both, as Word's Link to Previous. */
  readonly linked?: HeadersAndFooters;
  /**
   * The section takes its headers, footers, or both as its own: each kind it shows from the section before becomes
   * a copy in a part of its own, as Word's Link to Previous turned off does.
   */
  readonly own?: HeadersAndFooters;
  /**
   * Word's Different First Page (w:titlePg): the section's first page shows a header and footer of its own, each
   * blank where none is written, as Word gives a first page when the box is ticked.
   */
  readonly firstPage?: boolean;
  /**
   * The number its first page shows, where it restarts its page numbers as Word's page number format can (w:pgNumType
   * w:start, ECMA-376 17.6.12); null: its page numbers go on from the section before's.
   */
  readonly pageNumbersFrom?: number | null;
}
/** A header or footer a section is given new: which, and for which of its pages. */
export interface NewStory {
  readonly which: "header" | "footer";
  /** "even" turns on Word's Different Odd & Even Pages, which is the whole document's. */
  readonly pages: "every" | "first" | "even";
  /**
   * It starts as a copy of what those pages show now, empty where they show nothing, so that they show it still
   * whatever else the operation gives the section or the one before it.
   */
  readonly copy?: true;
}
/** The page setup of the section that holds `anchor`: its break's section mark, or any block of it. */
export interface SetSection extends PageSetup {
  readonly op: "set_section";
  readonly anchor: AnchorId;
  /**
   * The section after the break `anchor` marks instead: the body's last, where nothing follows that break, has no block
   * of its own to name it by.
   */
  readonly after?: true;
  /** How the section starts after the one before it: Word's Section start. */
  readonly start?: SectionStart;
  /**
   * Headers and footers made new where the section has none of its own of that kind, as Word's Insert > Header does:
   * each one empty paragraph in the Header or Footer style, untracked in either mode. The receipt names each one's
   * paragraph after the anchor, in this order. A first-page one turns firstPage on.
   */
  readonly make?: readonly NewStory[];
  /**
   * The tables that keep their widths though this changes the width of their section's text, which any other table
   * follows: the new ones whose widths the same save writes.
   */
  readonly keepWidths?: readonly AnchorId[];
}
