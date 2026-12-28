// What a program gives and gets of a deck (.pptx): each slide's lines as ao's folder writes them, with the numbers other
// programs know a slide and a shape by, a table's cells and a chart's figures as data, and edits by line or by those.
import type { Box, ChangeBase, ChangedBase, LineBase, Note, ReadingBase } from "../types.ts";

/** Where a line stands: on its slide, or in the notes for its speaker. */
export type DeckPart = "slide" | "notes";

export interface DeckCell {
  /** What an edit's `cell`, `columnAfter` or `removeColumn` names. */
  readonly cell: string;
  /** Its words in the notation of the lines: `**Total**`, a `↵` between two of its paragraphs. */
  readonly text: string;
}

/** What a chart draws, every point of it. */
export interface DeckChart {
  /** "clustered column", "line", "pie"; several joined by " and ". */
  readonly type: string;
  readonly title: string | null;
  readonly categories: readonly string[];
  /** A value for each category; null where the chart draws none. */
  readonly series: readonly { readonly name: string; readonly values: readonly (number | null)[] }[];
  /** Why its figures cannot be changed, as those of a workbook elsewhere; null where they can. */
  readonly readOnly: string | null;
}

/** A comment on a slide, or on one of its boxes, with its answers in their order. */
export interface DeckComment {
  /** What an edit's `answer`, `settle`, `reopen` or `uncomment` names. */
  readonly id: string;
  readonly author: string;
  /** As the file has it, "2027-05-04T09:00:00Z"; "" where it has none. */
  readonly date: string;
  readonly text: string;
  readonly settled: boolean;
  readonly answers: readonly { readonly id: string; readonly author: string; readonly date: string; readonly text: string }[];
}

/**
 * A slide's own line, a box (a placeholder, a text box, a shape, a picture, a table, a chart, a group), a paragraph, a
 * row, a line of a chart, a box's alt text, the notes' own line.
 */
export interface DeckLine extends LineBase {
  readonly part: DeckPart;
  /**
   * As ao's folder writes it, in inches, without the anchors and without what ao works out for an agent (how the words
   * fit, the lines that start with ⚑):
   * `# slide · layout "Title and Content"`, `title · x 0.50 y 0.30 w 9.00 h 1.25: What changes`,
   * `• Fees rise by **3%**` with two spaces before it for each level below the first, `| Boat | Fee |`,
   * `series "Boats": 12 · 30 · 44`, `alt: A boat at its berth`.
   */
  readonly text: string;
  readonly kind: "slide" | "box" | "paragraph" | "row" | "chart" | "alt" | "notes";
  /** Its slide's number, from 1, as shown; hidden slides count too. */
  readonly slide: number;
  /** Its slide's id in the file (`p:sldId`), which stays when slides move. */
  readonly slideId: number;
  /** The id of its shape in the file (`p:cNvPr`); null for a slide's own line and for the notes. */
  readonly shape: number | null;
  /** The line it stands under: a paragraph's, row's or alt text's is its box, a group's member's the group. */
  readonly under: string | null;
  /** A box's place; null for any other line, and for a box that takes its place from nothing. */
  readonly box: Box | null;
  /** A row's cells. */
  readonly cells?: readonly DeckCell[];
  /** On a chart's own line: what it draws. */
  readonly chart?: DeckChart;
  /** The comments on this slide or box; none for most lines. */
  readonly comments?: readonly DeckComment[];
}

/** The deck as a whole. */
export interface DeckFacts {
  /** The slides' width and height in points. */
  readonly size: { readonly width: number; readonly height: number };
  readonly title: string | null;
  readonly author: string | null;
  /** The language its properties name, as "en-GB"; null where they name none. */
  readonly language: string | null;
  readonly slides: readonly {
    /** The slide's own line. */
    readonly line: string;
    readonly slide: number;
    readonly slideId: number;
    readonly title: string | null;
    readonly layout: string;
    readonly section: string | null;
    readonly hidden: boolean;
    /** How it comes in, as "fade"; null where it just does. */
    readonly transition: string | null;
    /** Whether something on it moves or comes in by itself or at a click. */
    readonly animated: boolean;
  }[];
  /** Each layout with its places, as the lines of a new slide name them. */
  readonly layouts: readonly { readonly name: string; readonly places: readonly string[]; readonly slides: number }[];
  /** One for each master in use. */
  readonly themes: readonly {
    readonly name: string;
    readonly headingFont: string;
    readonly bodyFont: string;
    /** `{ dk1: "000000", accent1: "4F81BD", … }` */
    readonly colours: Readonly<Record<string, string>>;
  }[];
  /** From and to in slides' numbers; both null for a section without slides. */
  readonly sections: readonly { readonly name: string; readonly from: number | null; readonly to: number | null }[];
  /** The file carries a digital signature, which any change breaks. */
  readonly signed: boolean;
}

export interface DeckReading extends ReadingBase {
  readonly format: "deck";
  readonly lines: readonly DeckLine[];
  readonly facts: DeckFacts;
}

export type DeckEdit =
  /**
   * The line's new text, as a `Line` writes it; each further line of `text` is a new one after it. In a box's text its
   * place, its looks and its words may each be other ones.
   */
  | { readonly line: string; readonly text: string }
  /** New lines after a line: paragraphs, rows, boxes, or a whole slide after a slide's own line. */
  | { readonly after: string; readonly text: string }
  /** The line goes, a box with all it holds, a slide with its notes. */
  | { readonly remove: string }
  /** A line goes elsewhere with what stands under it: after another of its kind, or as the first of `under`'s. */
  | { readonly move: string; readonly after: string }
  | { readonly move: string; readonly under: string | null }
  /** The words of a box, a paragraph or a slide's notes, and nothing else of the line. */
  | { readonly line: string; readonly words: string }
  | { readonly line: string; readonly box: Box }
  | { readonly cell: string; readonly value: string }
  /** A new column with a cell for each row, or one taken out, by any of its cells. */
  | { readonly columnAfter: string; readonly values: readonly string[] }
  | { readonly removeColumn: string }
  /**
   * A chart's figures, all it draws from now on; what is left out stays. A series keeps its look by its name, or by its
   * place where the name is new.
   */
  | {
      readonly chart: string;
      readonly title?: string;
      readonly categories?: readonly string[];
      readonly series?: DeckChart["series"];
    }
  /** Another image (PNG, JPEG, GIF, TIFF, SVG) in a picture's frame, or a new picture on a slide, by its own line. */
  | { readonly picture: string; readonly bytes: Uint8Array; readonly alt?: string }
  | { readonly on: string; readonly bytes: Uint8Array; readonly alt: string; readonly box?: Box }
  /** A slide like another one, after a slide, first where `after` is null; `edits` name the lines of the one it is like. */
  | { readonly like: string; readonly after: string | null; readonly edits?: readonly DeckEdit[] }
  /** A comment on a slide or a box, an answer to one, and one settled, opened again or taken out. */
  | { readonly comment: string; readonly text: string }
  | { readonly answer: string; readonly text: string }
  | { readonly settle: string }
  | { readonly reopen: string }
  | { readonly uncomment: string };

/**
 * One thing that is different between two decks: of `change` between the file given and the one given back, of `compare`
 * between `old` and `now`. A line with other words in another place and another look is three of them, so that each can
 * be taken back by itself.
 */
export interface DeckChange extends ChangeBase {
  /** What `join`'s `only` takes: the same whichever of the two files is called the older. */
  readonly id: string;
  /**
   * "text": other words, or other figures of a chart. "place": the box stands elsewhere on its slide, or is larger,
   * smaller or turned. "moved": a slide, box, row, column or paragraph stands elsewhere in its order, or on another
   * slide. "format": the same words and place in another look, or a slide's layout, background, movements or whether it
   * is hidden. "comment": a comment on the slide or box; `was` and `now` are its words.
   */
  readonly kind: "text" | "added" | "removed" | "moved" | "place" | "format" | "comment";
  /** Null for what stands on no slide: a master's or layout's words and looks, the theme, the slides' size. */
  readonly part: DeckPart | null;
  readonly line: string | null;
  /** Of a change in a table's cell: the cell, by the name `read` gives it. `was` and `now` are then its words. */
  readonly cell?: string;
  /** Where the line stands in the newer file; for a removed one, in the older. */
  readonly slide: number | null;
  readonly slideId: number | null;
  readonly shape: number | null;
  /** The line in the older file, and where it stands there; null for an added one. */
  readonly oldLine: string | null;
  readonly oldSlide: number | null;
  readonly oldSlideId: number | null;
  readonly oldShape: number | null;
  /** Of an added or a moved line: the line of the newer file that it stands after; null for the first. */
  readonly after?: string | null;
  /** What changed where the two texts do not show it, as "18 pt → 24 pt", "hidden" or `on the layout "Title Slide"`. */
  readonly what?: string;
}

export interface DeckChanged extends ChangedBase {
  readonly format: "deck";
  readonly changes: readonly DeckChange[];
}

/** What two decks differ in, whoever made one of the other. */
export interface DeckCompared {
  readonly ok: true;
  readonly format: "deck";
  readonly changes: readonly DeckChange[];
  /** What a program that wrote the whole file anew lost or wrote its own way everywhere, which no person changed. */
  readonly notes: readonly Note[];
}

/** A place that `theirs` and `now` both changed, each its own way. The texts in each file; null where it is gone. */
export interface DeckClash {
  /** The change of `theirs`, as `compare(base, theirs)` names it. */
  readonly id: string;
  /** What of the line both changed. */
  readonly kind: DeckChange["kind"];
  readonly part: DeckPart | null;
  /** The line in the file given back; where it is gone there, in `theirs`. */
  readonly line: string | null;
  readonly slide: number | null;
  readonly slideId: number | null;
  readonly shape: number | null;
  readonly base: string | null;
  readonly theirs: string | null;
  readonly now: string | null;
  /** What theirs changed where the texts do not show it, as in a change. */
  readonly what?: string;
  /** "now" also where theirs could not stand: what it wrote in a row or column that `now` took out. */
  readonly stands: "now" | "theirs";
}

export interface DeckJoined {
  readonly ok: true;
  readonly format: "deck";
  /** `now` with what `theirs` changed; the bytes of `now` where nothing came over. */
  readonly file: Uint8Array;
  /** What came over: `compare(now, file)`. */
  readonly changes: readonly DeckChange[];
  readonly clashes: readonly DeckClash[];
  /** What a program that shows `theirs` has to change to show `file`: `compare(theirs, file)`. Empty: they read alike. */
  readonly forTheirs: readonly DeckChange[];
  readonly notes: readonly Note[];
}
