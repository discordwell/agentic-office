// The operations on the pictures of a Word document.
import type { AnchorId, FileId } from "./ids.ts";

/** A picture alone in a new paragraph (NewBlock.picture). */
export interface NewPicture {
  /** The session's file that holds it: a PNG, a JPEG, a GIF or a TIFF. */
  readonly image: FileId;
  /** The same picture as an SVG, which a program that reads one draws in its place. */
  readonly svg?: FileId;
  /** Its words for a reader who cannot see it. */
  readonly alt: string;
  /** In points; its own size where left out. Never wider or higher than the text's room there. */
  readonly width?: number;
}
/**
 * Gives picture `picture` (1-based, as set_alt counts them) of the block, or the floating one `anchor` names, another
 * size, in points, or another file's picture in the same frame. One side given, the other follows. Not a revision, as
 * Word tracks neither.
 */
export interface SetPicture {
  readonly op: "set_picture";
  readonly anchor: AnchorId;
  readonly picture: number;
  readonly width?: number;
  readonly height?: number;
  readonly image?: FileId;
  readonly svg?: FileId;
}
