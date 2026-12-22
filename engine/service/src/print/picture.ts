// A picture file as PDF pages, a page a picture (core/pdf/pictures), and what a receipt says of each: its pixels, the
// paper and whether it fills it, how it was turned, and how many of its pixels go to a printed inch.
import type { HandoutPaper, PrintSettings } from "@agentic-office/types";
import { openObjects, type ObjectDoc } from "../core/pdf/objects/index.ts";
import { picturePages, readPicture, scanOf, upright, type PictureFormat } from "../core/pdf/pictures/index.ts";
import { pageTree, sizeName } from "../core/pdf/read/index.ts";
import type { Drawn } from "./draw.ts";

export interface PicturePage {
  /** Pixels across and down, the picture upright. */
  readonly pixels: readonly [number, number];
  readonly paper: HandoutPaper;
  readonly landscape: boolean;
  /** Set to the paper's edges, as a scan of a page is; else inside a margin. */
  readonly fills: boolean;
  /** Its pixels to the printed inch. */
  readonly perInch: number;
  /** Turned or mirrored as the file says it was held. */
  readonly turned: boolean;
  /** The file ends before the picture does. */
  readonly cut: boolean;
}

export interface PictureDrawn {
  readonly kind: "picture";
  readonly format: PictureFormat;
  /** Why a picture that is no scan has its paper: written after its name, that of the pages it joins, or neither. */
  readonly paperFrom: "asked" | "beside" | "default";
  /** Its file names the place it was taken, which the PDF does not. */
  readonly place: boolean;
  readonly pages: readonly PicturePage[];
}

export type PictureSettings = Extract<PrintSettings, { readonly kind: "picture" }>;
export type ReadPicture = Extract<ReturnType<typeof readPicture>, { readonly ok: true }>;

/** The paper of its pages as their shapes and the settings give it; null where the pages it joins decide. */
export const paperOfPicture = (read: ReadPicture, settings: PictureSettings): HandoutPaper | null =>
  settings.paper ?? read.pages.map(scanOf).find((paper) => paper !== null) ?? null;

/** A picture read and placed; `beside`: the paper of the pages it joins, null for none. */
export function drawPicture(
  bytes: Uint8Array,
  settings: PictureSettings,
  beside: HandoutPaper | null,
): { readonly ok: true; readonly drawn: Drawn } | { readonly ok: false; readonly why: string; readonly kind: boolean } {
  const read = readPicture(bytes);
  return read.ok ? { ok: true, drawn: placePicture(read, settings, beside) } : read;
}

export function placePicture(read: ReadPicture, settings: PictureSettings, beside: HandoutPaper | null): Drawn {
  const asked = settings.paper;
  const { bytes, placed } = picturePages(read.pages, asked, beside);
  const pages = placed.map((at, i) => {
    const image = read.pages[i];
    const [w, h] = image === undefined ? [0, 0] : upright(image);
    return {
      pixels: [Math.round(w), Math.round(h)] as const,
      paper: at.paper,
      landscape: at.landscape,
      fills: at.fills,
      perInch: at.perInch,
      turned: image?.orientation !== 1,
      cut: image?.cut ?? false,
    };
  });
  const paperFrom = asked !== null ? "asked" : beside !== null ? "beside" : "default";
  const facts = { kind: "picture", format: read.format, paperFrom, place: read.place, pages } as const;
  return { pdf: bytes, pages: pages.length, producer: null, facts };
}

/** The paper of a PDF's pages: that of its first page of A4 or Letter; null when it has none. */
export function paperOfPages(doc: ObjectDoc): HandoutPaper | null {
  for (const page of pageTree(doc)) {
    const [paper] = sizeName(page).split(" ");
    if (paper === "A4" || paper === "Letter") return paper;
  }
  return null;
}

export async function paperOfPdf(bytes: Uint8Array): Promise<HandoutPaper | null> {
  const opened = await openObjects(bytes);
  return opened.ok ? paperOfPages(opened.doc) : null;
}
