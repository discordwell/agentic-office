// What a program reads and asks of what a Word file holds beside its words: its pictures and its charts.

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
  /** Of a scatter or a bubble chart, which has no categories: where each value stands across. */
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
   * `series` is every series it then draws, in their order, each with a value for each category; one keeps its look by its
   * name, or under a new name by its place, and a further one takes the next colour. `categories` alone are other names for
   * the same values. `title: null` takes the title off.
   */
  | {
      readonly chart: string;
      readonly title?: string | null;
      readonly categories?: readonly string[];
      readonly series?: readonly ChartSeries[];
    };
