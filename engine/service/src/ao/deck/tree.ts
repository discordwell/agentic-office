// A slide file read back: the tree parse.ts builds from a slide file's lines, the one shape the save compares, the
// base's file against the agent's. Line numbers count from 1, as an editor shows them.
import type { ChartStack } from "@agentic-office/types";
import type { SeriesAsks } from "../chart-series-asks.ts";
import type { ChartRows } from "./chart-rows.ts";

/** A slide's width and height in inches. */
export interface SlideSize {
  readonly w: number;
  readonly h: number;
}

/** A box in inches, as a piece line writes it. */
export interface InchBox {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  /** `x center` or `y middle` written: the piece goes to the slide's centre on that axis, whose figure is given. */
  readonly centred?: { readonly x: boolean; readonly y: boolean };
}

export interface ParaNode {
  readonly anchor: string | null;
  readonly level: number;
  readonly text: string;
  readonly line: number;
  /**
   * Written with no bullet: a line whose deck draws a bullet (not a number) written without it or the folder's `•`,
   * or a new line written with no bullet glyph in a box with a line written with one, outside a numbered list. Such a
   * line draws none.
   */
  readonly unbulleted: boolean;
  /** A new line written with a bullet, which it draws wherever it goes; its words hold none of it. */
  readonly bulleted?: true;
  /**
   * Its number, where it is a line of a numbered list; null for any other. Its words hold the number typed before them
   * only on a new line of a box the deck numbers no line in, where the place it goes to may draw no bullet (marks.ts).
   */
  readonly number: ListNumber | null;
}

/** A line's place in a numbered list. */
export interface ListNumber {
  /** The number it is written with, `3.`; null on a new line written with none in a list the deck numbers. */
  readonly mark: string | null;
  /** The number the list's first line is written with, and that line's anchor. */
  readonly first: string;
  readonly led: string | null;
}

export interface CellNode {
  readonly anchor: string | null;
  readonly text: string;
}

export interface RowNode {
  readonly cells: readonly CellNode[];
  readonly line: number;
}

export interface SeriesNode {
  readonly name: string;
  /** Its `· colour X` as written; null with none. */
  readonly colour: string | null;
  /** What its line says it is drawn as, `· as line · on second axis`; nothing where it says neither. */
  readonly asks: SeriesAsks;
  readonly values: readonly string[];
  /** The series' line ends "and N more values": its points past the shown ones are not written. */
  readonly cut: boolean;
  readonly line: number;
  /** Why its values read no one way, with what to write (chart-lists.ts); absent where they do. */
  readonly unread?: string;
  /** Which way its values are read, where another would do too. */
  readonly readAs?: string;
}

export interface ChartNode {
  readonly title: { readonly text: string; readonly line: number } | null;
  readonly axes: readonly { readonly axis: string; readonly text: string; readonly line: number }[];
  readonly categories: {
    readonly list: readonly string[];
    readonly cut: boolean;
    readonly line: number;
  } | null;
  readonly series: readonly SeriesNode[];
  /** Data labels that hold words of their own: `label "Series" 2: words`, by series name and point from 1. */
  readonly labels: readonly {
    readonly series: string;
    readonly point: number;
    readonly text: string;
    readonly line: number;
  }[];
  /** Where the legend sits, as the `legend:` line says; null with no such line. */
  readonly legend: { readonly text: string; readonly line: number } | null;
  /** The `text size:` line's value; null with no such line. */
  readonly sizes: { readonly text: string; readonly line: number } | null;
  /** The `number format:` line's value; null with no such line, for General. */
  readonly numberFormat: { readonly text: string; readonly line: number } | null;
  /** The `value axis:` line's value, `0 to auto`; null with no such line, where the application sets both ends. */
  readonly valueAxis: { readonly text: string; readonly line: number } | null;
  /** The `second value axis:` line's value, as `valueAxis`; null with no such line. */
  readonly secondAxis: { readonly text: string; readonly line: number } | null;
  /** The axes its gridlines run from, as its `gridlines:` line says; null with no such line: its values'. */
  readonly gridlines: { readonly text: string; readonly line: number } | null;
  /** `on` where its `data labels` line stands, else what that line says; null with none: no series but those that say so. */
  readonly labelled: { readonly text: string; readonly line: number } | null;
  /** The end a bar chart draws its first category's bar at, as its `first at` line says; null with no such line: as it is. */
  readonly firstAt: { readonly text: string; readonly line: number } | null;
  /** Where its categories' names stand, as its `labels:` line says; null with no such line: next to the axis. */
  readonly tickLabels: { readonly text: string; readonly line: number } | null;
  /** The colour of its words, as its `text colour:` line says; null with no such line: tx1, or not one plain colour. */
  readonly ink: { readonly text: string; readonly line: number } | null;
  /** How its series stack, as its `stacked` or `100% stacked` line says; null with no such line: side by side. */
  readonly stack: { readonly stack: ChartStack; readonly line: number } | null;
  /** Its lines end `and N more series`, which its file of points holds. */
  readonly more: boolean;
  /** Its points are read from its file of points (chart-rows.ts), changed first on this line. */
  readonly rows?: { readonly file: string; readonly line: number };
  /** Its file of points, changed first on this line, where the chart's lines change its points too. */
  readonly twice?: { readonly file: string; readonly line: number };
}

/** One composed piece of a `pieces` block: its keys as written, `text` possibly several times, each with its line. */
export interface ItemNode {
  readonly fields: readonly {
    readonly key: string;
    readonly value: string;
    readonly line: number;
  }[];
  readonly line: number;
}

export interface FlagNode {
  readonly text: string;
  readonly line: number;
  /** The anchor of the paragraph the flag sits under, or null for the piece's own. */
  readonly paragraph: string | null;
}

/** What a top-level line with no anchor starts: a new piece of one of these kinds, or a placeholder of a new slide. */
export type NewKind = "text box" | "shape" | "table" | "chart" | "pieces" | "picture" | "drawing" | "arrow" | "placeholder";

export interface PieceNode {
  readonly anchor: string | null;
  /** A new piece's line headed by an anchor of the agent's own making: that anchor, its name for the lines beside it. */
  readonly called?: string;
  /** The words after the anchor up to the box: a placeholder's name first. */
  readonly label: string;
  /** For a line with no anchor: what it starts; null for an anchored piece. */
  readonly kind: NewKind | null;
  readonly box: InchBox | null;
  /** The part of its line meant as its box that gives no four figures (parse-line.ts); null with none. */
  readonly badBox: string | null;
  /** The ` · `-parts after the box, the fit among them. */
  readonly facts: readonly string[];
  /** A one-paragraph piece's words, after `: `; null when the line holds none. */
  readonly text: string | null;
  readonly line: number;
  /** The last line of its block: its own line and every line under it. */
  readonly last: number;
  readonly depth: number;
  readonly paras: readonly ParaNode[];
  readonly rows: readonly RowNode[];
  readonly chart: ChartNode | null;
  readonly alt: { readonly text: string; readonly line: number } | null;
  /** The alt text's title, on its own `alt title:` line where the piece has one. */
  readonly altTitle: { readonly text: string; readonly line: number } | null;
  readonly flags: readonly FlagNode[];
  readonly members: readonly PieceNode[];
  readonly items: readonly ItemNode[];
  /** A new drawing's lines of SVG, each with its line in the file; none for any other piece. */
  readonly drawn: readonly { readonly text: string; readonly line: number }[];
}

export interface HeadNode {
  readonly anchor: string | null;
  /** The slide's place as the line says it, `slide 2`; null with none. */
  readonly number: number | null;
  readonly layout: string | null;
  readonly section: string | null;
  readonly hidden: boolean;
  /** What it says after `background`; null with none. */
  readonly background: string | null;
  /** Its other parts, as written: a transition, or one no form reads. */
  readonly others: readonly string[];
}

/**
 * A line no form reads, with why; a piece's line whose anchor the deck has for no piece, or a new piece's whose box is
 * none, with the piece it reads as.
 */
export interface Stray {
  readonly line: number;
  readonly why: string;
  readonly piece?: PieceNode;
}

export interface SlideDoc {
  readonly head: HeadNode | null;
  readonly pieces: readonly PieceNode[];
  readonly notes: { readonly anchor: string | null; readonly paras: readonly ParaNode[] } | null;
  /** The slide's own ⚑ lines, under its head line. */
  readonly flags: readonly FlagNode[];
  /** Lines no form reads, each with why. */
  readonly strays: readonly Stray[];
  /** On a new slide's file, the anchors its piece lines carry that the deck does not have. */
  readonly foreign: readonly string[];
  /** On a new slide's file, the lines read as a place of its layout whose name they do not write. */
  readonly readAs: readonly ReadAs[];
}

/** A new slide's line read as its layout's one open place for words: `typed`, the name it writes, null for none. */
export interface ReadAs {
  readonly line: number;
  readonly typed: string | null;
  readonly place: string;
}

/**
 * What the base knows of the anchors a file may name, which are pieces, and each paragraph's drawn bullet; and the
 * slides' size, which a line's `x center` and `y middle` are figured from.
 */
export interface Known {
  readonly size?: SlideSize;
  readonly pieces: ReadonlySet<string>;
  readonly bullets: ReadonlyMap<string, string>;
  /** The slide's lines are counted, an agenda's or a closing slide's: `• 1. words` is its first, numbered. */
  readonly counted?: boolean;
  /** Every anchor the folder's own slide files show, paragraphs' and cells' among them; with none, no name is made up. */
  readonly anchors?: ReadonlySet<string>;
  /** The categories and values of the folder's own chart lines, as those lines hold them (folderLists). */
  readonly lists?: ReadonlySet<string>;
  /** Each long chart's file of points, by the chart's anchor (chart-rows.ts). */
  readonly rows?: ReadonlyMap<string, ChartRows>;
}

/** Every piece of a slide, members included, depth first. */
export function allPieces(ps: readonly PieceNode[]): PieceNode[] {
  return ps.flatMap((p) => [p, ...allPieces(p.members)]);
}
