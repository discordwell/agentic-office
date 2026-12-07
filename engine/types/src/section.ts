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
}
/** The page setup of the section that holds `anchor`: its break's section mark, or any block of it. */
export interface SetSection extends PageSetup {
  readonly op: "set_section";
  readonly anchor: AnchorId;
}
