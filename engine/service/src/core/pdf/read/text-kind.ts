// A page's text kind and blankness: scanned when one image covers at least 90% of the crop box and no visible glyph is
// drawn; ocr_layer when such a page carries only invisible text; mixed when a covering image sits under visible text;
// none when the page draws no text and no covering image. Blank: nothing drawn inside the crop box but white fills.
// Inferred thresholds.
import type { EngineDoc, PdfTextKind } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import type { PageImage } from "./model.ts";
import type { PlacedChar } from "./lines.ts";

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

export const COVERING: number = 0.9;
const WHITE = /^#(?:f[0-9a-f]){3}$/iu;

export const isWhite = (rgb: string | null): boolean => rgb !== null && WHITE.test(rgb);

/** The share of the page that a rectangle covers, clipped to the page. */
export function coverOf(r: Rect, w: number, h: number): number {
  const x = Math.max(0, Math.min(r.x1, w) - Math.max(r.x0, 0));
  const y = Math.max(0, Math.min(r.bottom, h) - Math.max(r.top, 0));
  return w > 0 && h > 0 ? (x * y) / (w * h) : 0;
}

export function imagesOf(objects: readonly PageObject[], w: number, h: number): PageImage[] {
  return objects.flatMap((o) =>
    o.kind === "image" && coverOf(o.rect, w, h) > 0
      ? [
          {
            rect: o.rect,
            px: o.px ?? { w: 0, h: 0 },
            covers: Math.round(coverOf(o.rect, w, h) * 1000) / 1000,
          },
        ]
      : [],
  );
}

export function textKind(chars: readonly PlacedChar[], images: readonly PageImage[]): PdfTextKind {
  const covering = images.some((i) => i.covers >= COVERING);
  const visible = chars.some((p) => !p.invisible);
  const invisible = chars.some((p) => p.invisible);
  if (covering) return visible ? "mixed" : invisible ? "ocr_layer" : "scanned";
  return visible ? "real" : "none";
}

/** True when no visible glyph, image, shading, form or non-white paint lands inside the crop box. */
export function isBlank(
  chars: readonly PlacedChar[],
  objects: readonly PageObject[],
  w: number,
  h: number,
): boolean {
  if (chars.some((p) => !p.invisible)) return false;
  // A rule has no area, so a path lands on the page when it meets it at all.
  const lands = (r: Rect): boolean => r.x1 > 0 && r.x0 < w && r.bottom > 0 && r.top < h;
  return objects.every((o) => {
    if (!lands(o.rect) || o.kind === "text") return true;
    if (o.kind !== "path") return false;
    return (o.fill === null || isWhite(o.fill)) && (o.stroke === null || isWhite(o.stroke));
  });
}
