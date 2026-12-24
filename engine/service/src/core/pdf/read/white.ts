// White words on a ground the list of a page's drawing does not tell: a picture placed whole with its words and their
// band, as a slide on a handout is, a blend of colours, or a pattern, which the list gives as white. The page is drawn
// and its pixels are asked; where the list tells the ground, nothing is drawn. The list gives as white, too, the words a
// pattern colours or only an outline draws: the page is drawn with and without them, and what differs is their ink. And
// so a page that a pattern fills, by whose list it is blank.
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

/** Whether a page whose list has nothing but white shapes shows something all the same. */
export async function showsShapes(page: number, objects: PageHiddenInput["objects"], engine: Pick<EngineDoc, "render">): Promise<boolean> {
  if (!objects.some((o) => o.kind === "path" && (o.fill !== null || o.stroke !== null))) return false;
  const png = await engine.render(page, { longSidePx: LONG_SIDE, clip: null, withForms: false, bare: true }).catch(() => null);
  return png !== null && decodePng(png).rgb.some((v) => v < 0xf0);
}

/** Those of the white characters that the page shows by ink of their own; what one object draws is told by most of its letters, a form's each by itself. */
async function inked(p: PageHiddenInput, white: readonly EngineChar[], engine: Pick<EngineDoc, "stillShown">): Promise<Set<EngineChar>> {
  if (white.length === 0) return new Set();
  const shares = (await engine.stillShown?.(p.page - 1, white.map(({ rect, obj }) => ({ rect, obj, over: [] }))).catch(() => null)) ?? [];
  const ink = new Set(white.filter((_, k) => (shares[k] ?? null) !== null));
  const forms = new Set(p.objects.flatMap((o) => (o.kind === "form" ? [o.index] : [])));
  const together = Map.groupBy(white, (c) => (forms.has(c.obj) ? c : c.obj));
  return new Set([...together.values()].filter((all) => all.filter((c) => ink.has(c)).length * 2 >= all.length).flat());
}

/** The page with its white characters that show on a ground, or in a colour, only its drawing tells. */
export async function withShown(p: PageHiddenInput, engine: Pick<EngineDoc, "render" | "stillShown">): Promise<PageHiddenInput> {
  const white = p.chars.filter((c) => c.ch.trim() !== "" && whiteOnWhite(c, p.objects));
  const shown = await inked(p, white, engine);
  const asked = white.filter((c) => !shown.has(c) && untold(p, c));
  if (asked.length > 0) {
    const drawn = decodePng(await engine.render(p.page - 1, { longSidePx: LONG_SIDE, clip: null, withForms: false, bare: true }));
    const scale = LONG_SIDE / Math.max(p.w, p.h, 1);
    for (const c of asked) if (darker(drawn, c, scale) >= GROUND) shown.add(c);
  }
  return shown.size === 0 ? p : { ...p, shown };
}
