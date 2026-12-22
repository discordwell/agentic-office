// White words on a ground the list of a page's drawing does not tell: a picture placed whole with its words and their
// band, as a slide on a handout is, a blend of colours, or a pattern, which the list gives as white. The page is drawn
// once and its pixels are asked; where the list tells the ground, nothing is drawn.
import type { EngineDoc } from "@agentic-office/contracts";
import { decodePng, type Pixels } from "../projection/png.ts";
import { centre, holds, whiteOnWhite, type PageHiddenInput } from "./hidden.ts";
import type { EngineChar } from "./lines.ts";

/** The long side of the drawing asked, in pixels: a letter of 6 points is some 5 pixels high on it. */
const LONG_SIDE = 800;
/** The share of a letter's box that is not white where it stands on something darker: its own ink takes the rest. */
const GROUND = 0.3;

/** A form, a blend or a white fill at a character, drawn with it or before it. */
const untold = (p: PageHiddenInput, c: EngineChar): boolean =>
  p.objects.some(
    (o) =>
      (o.index < c.obj || (o.index === c.obj && o.kind === "form")) &&
      (o.kind === "form" || o.kind === "shading" || (o.kind === "path" && o.fill !== null)) &&
      holds(o.rect, centre(c.rect)),
  );

/** The share of a box's pixels that are not white, `scale` pixels to a point. */
function darker({ width, height, rgb }: Pixels, c: EngineChar, scale: number): number {
  const [x0, x1] = [Math.max(0, Math.floor(c.rect.x0 * scale)), Math.min(width, Math.ceil(c.rect.x1 * scale))];
  const [y0, y1] = [Math.max(0, Math.floor(c.rect.top * scale)), Math.min(height, Math.ceil(c.rect.bottom * scale))];
  let n = 0;
  for (let y = y0; y < y1; y++)
    for (let x = x0; x < x1; x++) {
      const at = (y * width + x) * 3;
      if (Math.min(rgb[at] ?? 255, rgb[at + 1] ?? 255, rgb[at + 2] ?? 255) < 0xf0) n++;
    }
  return n / Math.max(1, (x1 - x0) * (y1 - y0));
}

/** The page with its white characters that show on a ground only its drawing tells. */
export async function withShown(p: PageHiddenInput, engine: Pick<EngineDoc, "render">): Promise<PageHiddenInput> {
  const asked = p.chars.filter((c) => c.ch.trim() !== "" && whiteOnWhite(c, p.objects) && untold(p, c));
  if (asked.length === 0) return p;
  const drawn = decodePng(await engine.render(p.page - 1, { longSidePx: LONG_SIDE, clip: null, withForms: false, bare: true }));
  const scale = LONG_SIDE / Math.max(p.w, p.h, 1);
  return { ...p, shown: new Set(asked.filter((c) => darker(drawn, c, scale) >= GROUND)) };
}
