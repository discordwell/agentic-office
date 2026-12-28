// What a program gives and gets of a deck (.pptx): each slide's lines as ao's folder writes them, with the numbers other
// programs know a slide and a shape by, a table's cells and a chart's figures as data, and edits by line or by those.
import type { Box, ChangeBase, ChangedBase, ClashBase, ComparedBase, JoinedBase, LineBase, ReadingBase } from "../types.ts";

/** Where a line stands: on its slide, or in the notes for its speaker. */
export type DeckPart = "slide" | "notes";

export interface DeckCell {
  /** What an edit's `cell`, `columnAfter` or `removeColumn` names. */
  readonly cell: string;
  /** Its words in the notation of the lines: `**Total**`, a ` ¶ ` between two of its paragraphs. */
  readonly text: string;
  /** The cell it is joined to, whose words show in its place; not there for a cell that shows its own. */
  readonly joinedTo?: string;
}

export interface DeckSeries {
  readonly name: string;
  readonly values: readonly (number | null)[];
  /** Of a scatter or a bubble chart: where each point stands across, and a bubble's size. */
  readonly x?: readonly (number | null)[];
  readonly sizes?: readonly (number | null)[];
}

/** What a chart draws, every point of it. */
export interface DeckChart {
  /** "clustered column", "line", "pie"; several joined by " and ". */
  readonly type: string;
  readonly title: string | null;
  /** None for a scatter or a bubble chart, whose points stand at an `x`. */
  readonly categories: readonly string[];
  /** A value for each category, or for each `x`; null where the chart draws none. */
  readonly series: readonly DeckSeries[];
  /** Why its figures cannot be given anew, as those of a scatter chart; null where they can. */
  readonly readOnly: string | null;
  /**
   * The workbook elsewhere that its figures come from, by the name the deck has for it, and the cells of each series'
   * values; null where they are packed in the deck. `{ chart, workbook }` takes its figures anew from that workbook's bytes.
   */
  readonly source: { readonly workbook: string; readonly cells: readonly string[] } | null;
}

/** A comment on a slide, or on one of its boxes, with its answers in their order. */
export interface DeckComment {
  /** What an edit's `answer`, `settle`, `reopen` or `uncomment` names. */
  readonly id: string;
  readonly author: string;
  /** As the file has it, "2027-05-04T09:00:00.000"; "" where it has none. */
  readonly date: string;
  /** Its words, a `\n` between two paragraphs. */
  readonly text: string;
  /** Resolved. The comments that PowerPoint wrote before 2021 have no such state, and stay open. */
  readonly settled: boolean;
  readonly answers: readonly { readonly id: string; readonly author: string; readonly date: string; readonly text: string }[];
}

/**
 * What is wrong with how a box stands on its slide, by ao's own measure of its words, in points. A cover that was meant, a
 * caption on a picture or a badge on a card, is none, nor is what runs past a box where no viewer sees it.
 */
export interface DeckFits {
  /** Its words, or a table's rows, need the height `needs`, `by` more than there is, or, `across`, the width, where words are set not to break into lines. */
  readonly over?: { readonly by: number; readonly needs: number; readonly across?: true };
  /** The boxes behind it that it hides words of, or whose words or edges its own words run into, each with the part where they meet. */
  readonly covers?: readonly { readonly line: string; readonly wide: number; readonly high: number }[];
  /** It, or its words, run `by` past this edge of the slide; `wholly`: nothing of it is on the slide. */
  readonly outside?: { readonly side: "left" | "right" | "top" | "bottom"; readonly by: number; readonly wholly: boolean };
  /** All of it, a sentence for each, with what mends it where ao knows. */
  readonly said: string;
}

/**
 * A slide's own line, a box (a placeholder, a text box, a shape, a picture, a table, a chart, a group), a paragraph, a
 * row, a line of a chart, a box's alt text, the notes' own line.
 */
export interface DeckLine extends LineBase {
  readonly part: DeckPart;
  /**
   * As ao's folder writes it, in inches, without the {name} before it and without what ao works out for an agent (the
   * lines that start with ⚑): how the words fit stands in `fits`. A {name} within it is another line's or a cell's, as an arrow's ends are:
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
  /**
   * The words of a box, a paragraph or the notes as they are read, without marks and bullets: a `\n` between two
   * paragraphs, a `\v` for a line break within one. `{ line, words }` takes them back. The words in a SmartArt diagram
   * stand under its box, a line for each of its shapes. Null for a line that has none of its own, as a table's or a chart's.
   */
  readonly words: string | null;
  /** The bullet or the number a paragraph is drawn with; null for none, whatever its words begin with. */
  readonly bullet: string | null;
  /** A box's place, of a turned one the bounds it fills; null for any other line, and for a box that has none. */
  readonly box: Box | null;
  /** A row's cells. */
  readonly cells?: readonly DeckCell[];
  /** On a chart's own line: what it draws. */
  readonly chart?: DeckChart;
  /** The comments on this slide or box, in their order; not there for a line without any. */
  readonly comments?: readonly DeckComment[];
  /** On a box's own line, where `fits` was asked for: what is wrong with how it stands on the slide; not there where nothing is. */
  readonly fits?: DeckFits;
}

/** Something that stands on many slides, by its master or its layouts. */
export interface DeckMasterLine {
  readonly line: string;
  /** `text box "Stamp" · x 11.00 y 0.20 w 2.00 h 0.40: For members`, `words on the layout "Cover": Rowing club`. */
  readonly text: string;
  readonly words: string | null;
  /** Null for words told together, wherever they stand. */
  readonly box: Box | null;
  /** The numbers of the slides that show it. */
  readonly slides: readonly number[];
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
  /** Each layout of the masters in use with its places, as the lines of a new slide name them. */
  readonly layouts: readonly { readonly name: string; readonly places: readonly string[]; readonly slides: number }[];
  /**
   * What the masters and layouts draw on the slides, a stamp, a club's name or a logo, which is on no slide's own lines. An
   * edit names it as a line: `{ line, words }`, `{ line, box }`, `{ line, text }` and `{ remove }`.
   */
  readonly masters: readonly DeckMasterLine[];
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
  /** It holds macros, which stay as they are. */
  readonly macros: boolean;
}

export interface DeckReading extends ReadingBase {
  readonly format: "deck";
  readonly lines: readonly DeckLine[];
  readonly facts: DeckFacts;
}

export interface DeckFindEdit {
  readonly find: string;
  readonly text: string;
  readonly part?: DeckPart;
}

export type DeckEdit =
  /**
   * The line's new text, as a `Line` writes it; each further line of `text` is a new one after it. In a box's text its
   * place, its looks and its words may each be other ones.
   */
  | { readonly line: string; readonly text: string }
  /**
   * New lines after a line: paragraphs, rows, boxes, or a whole slide after a slide's own line. After null a slide goes
   * first of all, also in a deck that has none.
   */
  | { readonly after: string | null; readonly text: string }
  /** The line goes, a box with all it holds, a slide with its notes. */
  | { readonly remove: string }
  /** A line goes elsewhere with what stands under it: after another of its kind, or as the first of `under`'s. */
  | { readonly move: string; readonly after: string }
  | { readonly move: string; readonly under: string | null }
  /** A slide goes last in a section of the deck, by its name. */
  | { readonly move: string; readonly section: string }
  /** A slide is passed over in a show, or shown again; it takes another of the deck's layouts, by its name. */
  | { readonly slide: string; readonly hidden?: boolean; readonly layout?: string }
  /** The words of a box, a paragraph or a slide's notes, and nothing else of the line. */
  | { readonly line: string; readonly words: string }
  /**
   * Words that stand in one place of the deck, or of its `part`, become others, as in a Word file: in a point, a title, a
   * cell, the notes, a chart's names, or in what a master draws on many slides. The rest of the line stays, and the new
   * words look as those they replace. Several such edits may be of one line.
   */
  | DeckFindEdit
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
      /** Null, as `read` gives it for a chart without a title, leaves it so. */
      readonly title?: string | null;
      readonly categories?: readonly string[];
      readonly series?: DeckChart["series"];
    }
  /**
   * The workbook behind a chart, which "Edit Data" opens, keeps only what the chart is drawn from: its other sheets,
   * cells, names, comments, properties and links go. A formula stays where all it reads does, else its value. The fields
   * above can stand beside `trim`. The note `chart_trimmed` says what went.
   */
  | { readonly chart: string; readonly trim: true; readonly title?: string | null; readonly categories?: readonly string[]; readonly series?: DeckChart["series"] }
  /** A chart's figures as the workbook they come from has them now, by its bytes (`DeckChart.source`). */
  | { readonly chart: string; readonly workbook: Uint8Array }
  /** Another image (PNG, JPEG, GIF, TIFF, SVG) in a picture's frame, or a new picture on a slide, by its own line. */
  | { readonly picture: string; readonly bytes: Uint8Array; readonly alt?: string }
  | { readonly on: string; readonly bytes: Uint8Array; readonly alt: string; readonly box?: Box }
  /** A slide like another one, after a slide, first where `after` is null; `edits` name the lines of the one it is like. */
  | { readonly like: string; readonly after: string | null; readonly edits?: readonly DeckEdit[] }
  /**
   * A comment on a slide or a box, by `author`, an answer to one, and one settled, opened again or taken out with its
   * answers, or an answer alone. It is of the kind the deck's comments are, else of the kind PowerPoint writes since 2021.
   */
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
   * is hidden. "comment": a comment on the slide or box, or an answer to one; `was` and `now` are its words.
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
  /** Where several edits by words changed the line: all of them. */
  readonly edits?: readonly number[];
  /** What changed where the two texts do not show it, as "18 pt → 24 pt", "hidden" or `on the layout "Title Slide"`. */
  readonly what?: string;
}

export interface DeckChanged extends ChangedBase {
  readonly format: "deck";
  readonly changes: readonly DeckChange[];
  /** From the file given to the one given back. */
  readonly moved: readonly DeckMoved[];
}

/**
 * Where a slide or a box of the older file is in the newer, for a program that keeps places in a deck, as notes beside it:
 * a slide or a box that none of these names has the number it had. `shape` is null for a slide, with which all on it goes;
 * a box is named by its slide's number and its own. `to` is null for what was taken out, whose number something new may
 * have by now.
 */
export interface DeckMoved {
  readonly slideId: number;
  readonly shape: number | null;
  readonly to: { readonly slideId: number; readonly shape: number | null } | null;
}

/** What two decks differ in, whoever made one of the other. */
export interface DeckCompared extends ComparedBase {
  readonly format: "deck";
  readonly changes: readonly DeckChange[];
  /** From the older file to the newer one. */
  readonly moved: readonly DeckMoved[];
}

/** A place that `theirs` and `now` both changed, each its own way. */
export interface DeckClash extends ClashBase {
  /** What of the line both changed. */
  readonly kind: DeckChange["kind"];
  readonly part: DeckPart | null;
  /** In the file given back; where the line is gone there, in `theirs`. Null where it is on no slide. */
  readonly slide: number | null;
  readonly slideId: number | null;
  readonly shape: number | null;
  /** What theirs changed where the texts do not show it, as in a change. */
  readonly what?: string;
  /** The words of the new comments for which a box or a slide stands that the other side took out; left out where there is none. */
  readonly comments?: readonly string[];
}

export interface DeckJoined extends JoinedBase {
  readonly format: "deck";
  readonly changes: readonly DeckChange[];
  readonly clashes: readonly DeckClash[];
  readonly differs: readonly DeckChange[];
  /** From `now` to the file given back, as in `change`. */
  readonly moved: readonly DeckMoved[];
  /**
   * From `theirs` to the file given back, for a program that has `theirs` open: where both had put something in under one
   * number, that of `theirs` has another now.
   */
  readonly movedFromTheirs: readonly DeckMoved[];
}
