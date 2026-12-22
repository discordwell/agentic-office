// What the deck session tells the render about a draft: each slide's anchor and its top-level text pieces in spTree
// order, with the box each is drawn in and what core/fit measured. session/deck/layout.ts reads it.
import type { FitStatus } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";

export interface DeckPiece {
  readonly anchor: string;
  /** Its paragraphs' text, as the slide draws it. */
  readonly text: string;
  /** Points, slide space: origin top left, y down. */
  readonly box: Rect;
  /** core/fit's measure of its text in that box; null where it measured none. */
  readonly fit: FitStatus | null;
  /** The box grows to fit its text, so text below it moves its bottom edge. */
  readonly grows: boolean;
  /** The slide's date, footer or number, which the converter draws its own way: in another typeface, or not at all. */
  readonly footer: boolean;
}

export interface DeckSlide {
  readonly anchor: string;
  /** Its number in the deck, from 1, hidden slides counted, as deck.read numbers it. */
  readonly number: number;
  /** Shown in no slide show, so a converter may leave it out of the PDF. */
  readonly hidden: boolean;
  /** Pieces of it come or go by a click or in their own time, so its drawing shows at once what no viewer sees at once. */
  readonly clicks?: boolean;
  readonly pieces: readonly DeckPiece[];
  /** Every anchor of the slide's units: its pieces, their members and bullet groups. */
  readonly anchors: readonly string[];
}

export interface DeckLayout {
  readonly slides: readonly DeckSlide[];
}
