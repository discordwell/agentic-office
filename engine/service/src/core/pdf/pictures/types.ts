// A picture file read for a PDF's page: each page's image as a PDF holds one, its samples or its JPEG data, and how
// it stands. Nothing here is drawn or placed.

/** EXIF's and TIFF's orientation: 1 as stored, 2 to 8 mirrored or turned (TIFF 6.0, Orientation). */
export type Orientation = 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8;

export type ImageSpace =
  | { readonly t: "gray" | "rgb" | "cmyk"; readonly icc: Uint8Array | null }
  /** A palette of RGB triples. */
  | { readonly t: "indexed"; readonly rgb: Uint8Array };

export type ImageData =
  /** A JPEG as it is; `transform`: its colour transform where its own markers do not say it to a PDF's reader. */
  | { readonly t: "jpeg"; readonly bytes: Uint8Array; readonly transform: 0 | null }
  /** Deflated rows, each with PNG's filter byte. */
  | { readonly t: "png_rows"; readonly bytes: Uint8Array };

export interface PageImage {
  /** Pixels across and down as stored, before the orientation. */
  readonly w: number;
  readonly h: number;
  readonly orientation: Orientation;
  /** A pixel's height over its width: 1 but for a fax. */
  readonly tall: number;
  readonly bits: 1 | 2 | 4 | 8 | 16;
  readonly space: ImageSpace;
  /** Each sample reads as its inverse: an Adobe CMYK JPEG, a fax's white 0. */
  readonly inverted: boolean;
  readonly data: ImageData;
  /**
   * How much of each pixel shows, a byte a pixel, deflated: given where it was asked for and some are clear. The samples
   * are then the picture's own; without it a clear picture is laid on white.
   */
  readonly alpha?: Uint8Array;
  /** The file ends before the picture does. */
  readonly cut: boolean;
}

export type PictureFormat = "JPEG" | "PNG" | "TIFF";

export type PictureRead =
  | {
      readonly ok: true;
      readonly format: PictureFormat;
      readonly pages: readonly PageImage[];
      /** It names the place it was taken (EXIF's GPS), which the PDF does not. */
      readonly place: boolean;
    }
  /** `why` goes on from the file's name: "is a HEIC picture, ..."; `kind`: it is a whole picture of a kind not read. */
  | { readonly ok: false; readonly why: string; readonly kind: boolean };

/** A picture that cannot be read, thrown inside a reader and caught at its door. */
export class Unread extends Error {}
/** A whole picture, coded in a way that is not read here: another program can save it as one that is. */
export class OtherCoding extends Unread {}
