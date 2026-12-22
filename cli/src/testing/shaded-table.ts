// A table of a test deck with its rows filled and its words coloured cell by cell, as a script does it.
import { partsRewritten } from "./decks.ts";

export interface RowLook {
  /** Each cell's own fill; absent: what the table's style gives. */
  readonly fill?: string;
  readonly ink?: string;
}

const solid = (rgb: string): string => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
const drawn = (row: string, { fill, ink }: RowLook): string => {
  const inked = ink === undefined ? row : row.replace(/<a:rPr([^>]*)\/>(?=<a:t>)/gu, `<a:rPr$1>${solid(ink)}</a:rPr>`);
  return fill === undefined ? inked : inked.replaceAll("<a:tcPr/>", `<a:tcPr>${solid(fill)}</a:tcPr>`);
};

/** The deck with the rows of the table on its `slide`th slide, from 1, in these looks, one a row. */
export const shaded = (deck: Uint8Array, slide: number, looks: readonly RowLook[]): Uint8Array =>
  partsRewritten(deck, (d) => d.slides.slice(slide - 1, slide).map((s) => s.part), (xml) => {
    let at = 0;
    return xml.replace(/<a:tr [\s\S]*?<\/a:tr>/gu, (row) => drawn(row, looks[at++] ?? {}));
  });
