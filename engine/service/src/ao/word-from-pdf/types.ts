// A Word file read from a PDF: its blocks in reading order, its page set-up and looks, and what the receipt says. The
// reading (read.ts, shape.ts) gives the blocks; folder.ts writes them as the body.md and styles.md lines a save takes.
import type { InlineToken, PdfHiddenFact } from "@agentic-office/contracts";
import type { TypedOn } from "./text-boxes.ts";

export type NumberStyle = "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman";

/** How one level of a list marks its items, as Word writes it. */
export type LevelMark =
  | { readonly k: "bullet"; readonly sign: string }
  | { readonly k: "number"; readonly style: NumberStyle; readonly before: string; readonly after: string; readonly start: number };

/** One level of a Word list, its places in points from the page's left edge. */
export interface ListLevel {
  readonly mark: LevelMark;
  /** Where its markers start, and where its items' words and the lines under them do. */
  readonly x0: number;
  readonly at: number;
  /** Where its markers end, when its numbers stand flush there and not where they start. */
  readonly flush: number | null;
  /** Its items' further lines go back to where the marker starts. */
  readonly loose: boolean;
}

/** A Word list: the levels its items use, by level from 0. */
export type WordList = ReadonlyMap<number, ListLevel>;
export type HeadingLevel = 1 | 2 | 3;

/** A run's face as the PDF draws it: its font as the PDF names it, size in points, weight, slant and colour. */
export interface Face {
  readonly font: string;
  readonly size: number;
  readonly bold: boolean;
  readonly italic: boolean;
  /** Upper-case hex, "000000" for black. */
  readonly color: string;
}

/** Text set in columns of one width: how many, how wide each and the white between two, in points. */
export interface InColumns {
  readonly count: number;
  readonly width: number;
  readonly gap: number;
}

/** One block of the Word file, with the PDF page it starts on, from 1. */
export type WordBlock = (
  | { readonly k: "title"; readonly page: number; readonly text: readonly InlineToken[] }
  | { readonly k: "subtitle"; readonly page: number; readonly text: readonly InlineToken[] }
  | {
      readonly k: "heading";
      readonly page: number;
      readonly level: HeadingLevel;
      readonly text: readonly InlineToken[];
      /** Its own space before, in points, where text in columns starts or ends with it. */
      readonly before?: number;
    }
  | {
      readonly k: "paragraph";
      readonly page: number;
      readonly text: readonly InlineToken[];
      /** The next line follows at the line pitch: a line the PDF ends short, as an address's, with no space after. */
      readonly tight?: true;
      /** Its own space before, in points, where the PDF sets it further down than body text's usual gap. */
      readonly before?: number;
      /** Where it starts from the page's left edge, in points, for one that stands under an item's words. */
      readonly from?: number;
    }
  | {
      readonly k: "item";
      readonly page: number;
      /** Its list, by its place among the file's, and its level there, from 0. */
      readonly list: number;
      readonly level: number;
      /** The sign or number the PDF prints before it; "" for a shape. */
      readonly label: string;
      readonly bullet: boolean;
      readonly text: readonly InlineToken[];
      /** The space after it, in points, where the PDF leaves another than its style gives; null for the style's. */
      readonly gap: number | null;
    }
  /** A table: its rows of cells, and its look as the PDF draws it. */
  | ({ readonly k: "table"; readonly page: number } & TableLook)
  /** A row of a table not read as a grid, its cells apart by tabs. */
  | {
      readonly k: "row";
      readonly page: number;
      readonly cells: readonly string[];
      /** A tab stop for each cell after the first, where its column starts, or ends when its cells stand right. */
      readonly stops: readonly TabAt[];
    }
  /** The end of a section, with its page set-up: the next starts on a new page, or under it where only its columns end. */
  | { readonly k: "section"; readonly page: number; readonly setup: PageSetup; readonly goesOn: boolean }
  /** The empty line under columns that end level at the file's end: a section needs a paragraph. */
  | { readonly k: "empty"; readonly page: number }
) & {
  /** The columns it is set in; none for one across the page. */
  readonly columns?: InColumns;
  /** It starts a page, as in the PDF, where the page before ends well short of its foot. */
  readonly newPage?: boolean;
  /** A title's, heading's or paragraph's own space after, in points, where a table follows it: a table has none before. */
  readonly after?: number;
};

/** How a cell's lines stand in their column. */
export type CellAlign = "left" | "right" | "centre";

/** A cell of a table: its words, its fill as six upper-case hex digits or null for none, and its lines' alignment. */
export interface TableCell {
  readonly text: readonly InlineToken[];
  readonly fill: string | null;
  readonly align: CellAlign;
}

/** A table's rows and look, as a PDF draws them. */
export interface TableLook {
  readonly rows: readonly (readonly TableCell[])[];
  /** Its first row is set apart as its header row. */
  readonly header: boolean;
  /** Each column's width in points: its words and the room beside them. */
  readonly widths: readonly number[];
  /** The room between two columns' words, a cell's left and right margins together, in points. */
  readonly gutter: number;
  /** The rules it draws down between its columns: none, or light or dark ones. */
  readonly lines: "none" | "light" | "dark";
  /** How high its rows of one line stand, in points; null where it cannot be read. */
  readonly height: number | null;
  /** The font and size most of its words are set in; null where it has none. */
  readonly face: Face | null;
}

/** A tab stop at a distance from the page's left edge, in points. */
export interface TabAt {
  readonly at: number;
  readonly right: boolean;
}

/** Margins in points. */
export interface Margins {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
}

/** The page set-up: the paper as the folder names it ("A4", "Letter", "612 × 1008 pt"), how it lies, the margins. */
export interface PageSetup {
  readonly paper: string;
  readonly landscape: boolean;
  readonly margins: Margins;
  /** A paper of ISO 216, whose lengths are said in millimetres. */
  readonly metric: boolean;
  /** How many columns its text is set in, where more than one. */
  readonly columns?: number;
  /** Its lines start at the right: the left margin here is the one they start from (direction.ts). */
  readonly mirrored?: true;
}

/** A style's look as the PDF draws it: its face, and for body text its line spacing and space after, in points. */
export interface StyleLook {
  readonly face: Face;
  /** The baseline pitch over the size, for body text; null where the PDF gives no two lines to measure. */
  readonly pitch?: number | null;
  readonly before?: number | null;
  readonly after?: number | null;
  readonly centered?: boolean;
  readonly justified?: boolean;
}

/** A font the Word file names in place of the PDF's: the PDF's family, Word's, and whether their widths are one. */
export interface FontSwap {
  readonly from: string;
  readonly to: string;
  readonly sameWidths: boolean;
}

/** What the receipt says of a form: its values and boxes in the file, and its fields that give the file no words. */
export interface FormSaid {
  readonly values: number;
  readonly boxes: number;
  /** The values and signs put in, each on its page. */
  readonly words: readonly { readonly page: number; readonly text: string }[];
  /** The names of fields with no value, as the page or the field names them. */
  readonly empty: readonly string[];
  /** Values the page does not show, or shows on a scan: each field's name and value. */
  readonly unplaced: readonly { readonly name: string; readonly value: string; readonly page: number }[];
}

/** What the reading found that the Word file does not carry as the PDF has it, by page from 1. */
export interface NotCarried {
  /** Pages that are pictures of a page: no words to read. */
  readonly scans: readonly number[];
  /** Where those pages stood: after or before which words of the file. */
  readonly stood: readonly { readonly pages: readonly number[]; readonly side: "after" | "before"; readonly words: string }[];
  /** Pages a picture covers with a few words set over it: only those are text. */
  readonly written: readonly number[];
  /** Pages of drawings with no words and no picture. */
  readonly drawn: readonly number[];
  /** Tables whose words do not fall into columns, each written as paragraphs, a row a paragraph, by page and rows. */
  readonly tables: readonly { readonly page: number; readonly rows: number }[];
  /** Cells of its tables not read with confidence: the page a table starts on, the row of it from 1, and why. */
  readonly unsure: readonly { readonly page: number; readonly row: number; readonly why: string }[];
  /** Pages set in columns of different widths, read down each column and laid as one. */
  readonly columns: readonly number[];
  /** Running headers and footers left out, each with an example of its words. */
  readonly running: readonly string[];
  /** The pages that print their number, and the words of the first such line ("Page 1 of 2"; null for a bare one). */
  readonly numbered: readonly number[];
  readonly numberedAs: string | null;
  /** A form's values, words of the Word file, and its fields that give none; null for a PDF with no form. */
  readonly form: FormSaid | null;
  /** Words typed on the pages as text boxes: those that are words of the file, and those that are not. */
  readonly typed: TypedOn;
  /** Words set aslant over a page, as a watermark, by page. */
  readonly aslant: readonly { readonly page: number; readonly text: string }[];
  /** Where a page draws signs it gives no letter for, by the words before them ("" for none). */
  readonly letterless: readonly { readonly page: number; readonly text: string }[];
  /** Words a line's end parts that stand nowhere else in the PDF, as the file has them: whole, or with their hyphen. */
  readonly hyphened: readonly { readonly page: number; readonly text: string }[];
  /** Pages with nothing on them, which the Word file has no page for. */
  readonly blank: readonly number[];
  /** Pages that are scans with a text layer under them, whose words are the layer's. */
  readonly layered: readonly number[];
  /** Pages that hold pictures (a scan aside). */
  readonly pictures: readonly number[];
  readonly fonts: readonly FontSwap[];
  /** The pages of the PDF's notes, one a note, and the names of the files it holds attached: neither is carried. */
  readonly notes: readonly number[];
  readonly attachments: readonly string[];
  /**
   * Text on the pages that no reader of them sees, which the Word file leaves out: white, invisible, under a box, on a
   * layer that is switched off.
   */
  readonly unseen: readonly UnseenText[];
}

/** Characters of a page the PDF does not show, by kind. */
export interface UnseenText {
  readonly fact: Extract<PdfHiddenFact, { readonly page: number }>["fact"] | "layer_off";
  readonly page: number;
  readonly chars: number;
}
