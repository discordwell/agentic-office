// What a program reads and asks of what a Word file holds beside its words: its pictures and charts, its pages, their
// heads and feet, its styles.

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

export interface ChartSeries {
  readonly name: string;
  /** One for each category; null where the chart draws none. */
  readonly values: readonly (number | null)[];
  /** Of a scatter or a bubble chart, which has no categories: where each value stands across. A chart of categories takes none. */
  readonly x?: readonly (number | null)[];
  /** Of a bubble chart: how large each bubble is. */
  readonly sizes?: readonly (number | null)[];
}

/** What a chart draws. The same drawing is among the line's pictures, with its size and its alt text. */
export interface Chart {
  /** What an edit's `chart` names: the `id` its drawing has among the pictures. */
  readonly id: string;
  /** As the page shows it, also where Word puts the words there: the name of its one series, or "Chart Title". */
  readonly title: string | null;
  /**
   * "column", "bar", "line", "pie", "doughnut", "area", "scatter", "bubble", "radar", "stock", "surface", "waterfall",
   * "sunburst", … whether it stacks its series or stands in space; "column and line" for two in one.
   */
  readonly kind: string;
  /** Their names as the axis shows them, those of several levels as "2027 Q1"; none for a scatter or a bubble chart. */
  readonly categories: readonly string[];
  readonly series: readonly ChartSeries[];
  /** Why `change` can give it no other figures, as a waterfall chart; null where it can. */
  readonly readOnly: string | null;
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
  /** Its lines, by the names they have among the file's; none where these pages are apart and show nothing. */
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

/** What a paragraph style gives the paragraphs that have it, with what it takes from the style it is based on. */
export interface Look {
  /** The typeface of its Latin letters; null where the file names none. */
  readonly font: string | null;
  /** In points, as every length here. */
  readonly size: number | null;
  readonly bold: boolean;
  readonly italic: boolean;
  /** Six hex digits; null for the automatic colour. */
  readonly color: string | null;
  readonly before: number;
  readonly after: number;
  /** In lines, as 1.15; null for a height in points. */
  readonly line: number | null;
  readonly align: "left" | "center" | "right" | "justify";
  readonly left: number;
  readonly right: number;
  /** The first line's indent; negative where the others hang under it. */
  readonly first: number;
  readonly keepWithNext: boolean;
  readonly keepLines: boolean;
  readonly pageBreakBefore: boolean;
  /** "other": sides that none of these words says, which `change` does not take. */
  readonly border: { readonly sides: "none" | "box" | "top" | "bottom" | "left" | "other"; readonly color?: string | null };
  /** Six hex digits; null for none. */
  readonly fill: string | null;
}

/** A paragraph style that paragraphs of the file have. */
export interface Style {
  /** Its name, as Word shows it. */
  readonly style: string;
  readonly paragraphs: number;
  readonly basedOn: string | null;
  readonly look: Look;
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
   * What is given of a chart takes the place of what it has, on the page and in the workbook that "Edit Data" opens.
   * `series` is every series it then draws, in their order, each with a value for each category. One keeps its look by
   * its name, or under a new name by its place; a further one takes the look of the one before it, in the next colour.
   * `categories` alone are other names for the same values. What is drawn at one category alone, as a column in a colour
   * of its own or a label, goes with the name of the category. `title: null` takes the title off.
   */
  | {
      readonly chart: string;
      readonly title?: string | null;
      readonly categories?: readonly string[];
      readonly series?: readonly ChartSeries[];
      /**
       * That workbook keeps only what the chart is drawn from: its other sheets, cells, names, comments, properties and
       * links go. A formula stays where all it reads does, else its value. The note `chart_trimmed` says what went.
       */
      readonly trim?: true;
    }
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
  /** What is given of a style's look changes, for every paragraph that has it. One of Word's own may be new to the file. */
  | { readonly style: string; readonly look: Partial<Look> }
  /** A new style based on another, which it looks like but for `look`. */
  | { readonly newStyle: string; readonly like: string; readonly look?: Partial<Look> }
  /** The style of these lines, each a paragraph, a heading or a list item. */
  | { readonly lines: readonly string[]; readonly style: string }
  /**
   * A new list of contents, in the look of the file's own contents styles or Word's, its entries written with their words,
   * numbers and links. Page numbers are known only to a program that draws the pages: an entry shows none until Word
   * brings the list up to date, which a note, `pages_unknown`, says. A note, `entry_short`, names each heading that holds
   * what no entry here does, as an equation.
   */
  | (Place & { readonly contents: NewContents })
  /**
   * The file's lists of contents and captions brought up to date with the call's other edits. `pages`, from a program that
   * has drawn the file: the page of each line, by its `line` or its `para`, or by the w14:paraId of a paragraph in a cell
   * or a control, as the place of the page in the file, counted from 1; ao writes the number that the page has there.
   * Name every heading and the first line of each section, or simply every line: a number that the pages do not prove is
   * not written, which a note, `pages_unknown`, says. A list whose numbers are all given asks no more on opening.
   */
  | { readonly refresh: "contents"; readonly pages?: Readonly<Record<string, number>> }
  /**
   * A new caption, its words in the notation of a line's text. Its number is counted by Word's own field, and the
   * captions after it count on. It looks as the file's own captions do, else as Word's. `label` left out is that of the
   * file's captions of such things, else "Table" beside a table and "Figure" elsewhere. Captions whose number is typed
   * are not counted, which a note, `captions_typed`, says.
   */
  | (Place & { readonly caption: string; readonly label?: string })
  /**
   * A new footnote whose mark stands after the words `on` of a line of the body as the call's other edits leave it, the
   * `nth` of them from 1, or after all of its words. Each line of `text` is a paragraph of it, in the notation of a line.
   */
  | { readonly footnote: string; readonly text: string; readonly on?: string; readonly nth?: number }
  /** The same at the end of the document. */
  | { readonly endnote: string; readonly text: string; readonly on?: string; readonly nth?: number };
