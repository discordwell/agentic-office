// What a program reads and asks of what a Word file holds beside its words: its pictures, its pages, their heads and feet.

/** Something drawn that a line shows. */
export interface Picture {
  /** What an edit's `picture` names: the same at every read of the same file. */
  readonly id: string;
  /** "drawing": a shape, a group of them or a diagram, which has a size and no file that another could replace. */
  readonly kind: "picture" | "chart" | "drawing";
  /** Its words for a reader who cannot see it; "" where it has none. */
  readonly alt: string;
  /** Its size on the page, in points. */
  readonly width: number;
  readonly height: number;
  /** It stands at a place of its own with the text round it, and not in the line as a word does. */
  readonly floating: boolean;
}

/** A picture's file: a PNG, a JPEG, a GIF or a TIFF, or an SVG with `png` beside it. */
export interface PictureFile {
  readonly file: Uint8Array;
  /** With an SVG: the same picture as a PNG, which programs show that draw no SVG. */
  readonly png?: Uint8Array;
}

/** A new picture, in a paragraph of its own. */
export interface NewPicture extends PictureFile {
  /** Its words for a reader who cannot see it; "" for one that only adorns. */
  readonly alt: string;
  /**
   * In points; its height follows. Left out, it has its own size. It is never wider than the text column nor higher than
   * the page's text: a note, `picture_fitted`, says where it is smaller than asked.
   */
  readonly width?: number;
}

/** Which pages of a section a header or footer is on: "first" and "even" are apart where the section has one for them. */
export type HeadPages = "all" | "first" | "even";

/** A header or a footer that a section's pages show. */
export interface Head {
  readonly head: "header" | "footer";
  readonly pages: HeadPages;
  /** Its lines, by the names they have among the file's. */
  readonly lines: readonly string[];
  /** The section has it for itself; else it shows the section before's, and a change of it is one of both. */
  readonly own: boolean;
}

/** What is given of a section's page changes, all lengths in points. */
export interface Page {
  /** Its paper by name, or its two sides. */
  readonly paper?: "A3" | "A4" | "A5" | "Letter" | "Legal" | { readonly width: number; readonly height: number };
  /** Turned, a page's margins turn with it, as Word turns them. */
  readonly orientation?: "portrait" | "landscape";
  readonly margins?: { readonly top?: number; readonly right?: number; readonly bottom?: number; readonly left?: number };
  /** Columns of text, 1 to 16. */
  readonly columns?: number;
  /** The number its first page shows; null: its numbers go on from the section before's. */
  readonly numbersFrom?: number | null;
  /** How it starts after the section before it. */
  readonly start?: "nextPage" | "continuous" | "evenPage" | "oddPage";
}

/** A list that Word makes from the document: of its headings, or of its captions with one label. */
export interface NewContents {
  /** The headings listed, from level 1 to this one, 1 to 9; 3 where it is left out. */
  readonly levels?: number;
  /** In place of the headings: the captions with this label, "Figure", "Table" or another that captions of the file have. */
  readonly of?: string;
  /** A line over the list, in the notation of a line's text; none where it is left out. */
  readonly title?: string;
}

/** Where a new line or list goes: after a line of the file, or before one. */
export type Place = { readonly after: string } | { readonly before: string };

export type ObjectEdit =
  /** A new picture after a line of the file. */
  | { readonly after: string; readonly picture: NewPicture }
  /**
   * What is given of a picture changes: its size, in points, one side following the other; its file, which takes the
   * frame the old one had, whole and not stretched, or with a size given as well a frame of its own shape; its alt text.
   */
  | ({
      readonly picture: string;
      readonly width?: number;
      readonly height?: number;
      readonly alt?: string;
    } & Partial<PictureFile>)
  /**
   * A header or footer where the file, or the section named, has none of its own: a line of `text` is a paragraph, and
   * `⟦field PAGE⟧` and `⟦field NUMPAGES⟧` are the page's number and how many there are. With no `section` it is the whole
   * file's, or for "first" the file's first page's; with one, by its place from 1, that section's alone. What any other
   * page shows stays as it was. One that is there is changed by its lines, as any other line.
   */
  | {
      readonly head: "header" | "footer";
      readonly text: string;
      readonly pages?: HeadPages;
      readonly section?: number;
    }
  /** Another page for a section of the file, by its place from 1. */
  | { readonly section: number; readonly page: Page }
  /** A new section from this line of the body on, to where the section it stands in ends, with this page or the same. */
  | { readonly before: string; readonly section: Page }
  /**
   * A new list of contents, in the look of the file's own contents styles or Word's, its entries written with their words,
   * numbers and links. Page numbers are known only to a program that draws the pages: an entry shows none until Word
   * brings the list up to date, which a note, `pages_unknown`, says.
   */
  | (Place & { readonly contents: NewContents })
  /**
   * A new caption, its words in the notation of a line's text. Its number is counted by Word's own field, and the
   * captions after it count on. It looks as the file's own captions do, else as Word's. `label` left out is that of the
   * file's captions of such things, else "Table" beside a table and "Figure" elsewhere.
   */
  | (Place & { readonly caption: string; readonly label?: string });
