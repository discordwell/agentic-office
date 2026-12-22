// What stands in a deck, counted the same way in an old one and in the one made from it.

/** What is counted by number in a deck; an object is a chart, a film, a sound or a file of another program in it. */
export type DeckThing = "tables" | "pictures" | "objects" | "comments";

export interface DeckSlide {
  /** The words of its text boxes, shapes and tables, without its footer's and without numbers and dates of a field. */
  readonly words: readonly string[];
  readonly notes: readonly string[];
  readonly hidden: boolean;
}

export interface DeckStands {
  readonly slides: readonly DeckSlide[];
  readonly things: Readonly<Record<DeckThing, number>>;
  /** The words of the footers its slides show. */
  readonly footers: readonly string[];
  readonly comments: readonly string[];
  /** Pictures the file only links, which stand elsewhere. */
  readonly linked: number;
  readonly macros: boolean;
}
