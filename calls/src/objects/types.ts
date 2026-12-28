// What a program reads and asks of what a Word file holds beside its words: its pictures.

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
    } & Partial<PictureFile>);
