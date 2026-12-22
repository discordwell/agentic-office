// The size of ao look's drawings, one switch for every format: --zoom, a multiple of the 1,000 pixels a page's or
// slide's long side has, and the pixels said, so a picture asked for at a size is made at it.
import { RENDER_LONG_SIDE_PX } from "@agentic-office/contracts";

const SIDE = RENDER_LONG_SIDE_PX.toLocaleString("en-US");

export const ZOOM_TAKES: string = `--zoom takes a number from 1 to 4, such as 1.5: 1 draws a page's long side ${SIDE} pixels long`;

/** The multiple a look asks for, 1 where it asks for none; null when it is no number from 1 to 4. */
export function zoomOf(asked: string | undefined): number | null {
  const zoom = Number(asked === undefined ? 1 : asked.trim() === "" ? Number.NaN : asked);
  return zoom >= 1 && zoom <= 4 ? zoom : null;
}

/** The long side of a drawing at `zoom`, in whole pixels. */
export const longSidePx = (zoom: number): number => Math.round(RENDER_LONG_SIDE_PX * zoom);

interface Pixels {
  readonly w: number;
  readonly h: number;
}

/** A PNG's size, from its IHDR chunk. */
export function pixelsOf(png: Uint8Array): Pixels {
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  return { w: view.getUint32(16), h: view.getUint32(20) };
}

const said = (p: Pixels): string =>
  `${p.w.toLocaleString("en-US")} × ${p.h.toLocaleString("en-US")} pixels`;

/** ", at 1,414 × 2,000 pixels", each size once where the pages' shapes differ, and "" where nothing was drawn. */
export function sizesSaid(drawn: readonly Pixels[]): string {
  const sizes = [...new Set(drawn.map(said))];
  if (sizes.length > 3)
    return `, their long side ${Math.max(...drawn.map((p) => Math.max(p.w, p.h))).toLocaleString("en-US")} pixels`;
  return sizes.length === 0 ? "" : `, at ${sizes.join(" and ")}`;
}
