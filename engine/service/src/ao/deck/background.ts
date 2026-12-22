// The background a slide, layout or master declares (p:bg, ECMA-376 Part 1, 19.3.1.1): a colour, a picture by its
// relationship and its fill rectangle, a gradient by its colours, or a pattern; the theme's own background styles past the first are no colour alone.
import { colorIn } from "./cells.ts";

type Color = NonNullable<ReturnType<typeof colorIn>>;

/** How far a picture runs past each edge, as a share of the slide; below nought, how far it stops short. */
type Sides = Readonly<Record<"l" | "t" | "r" | "b", number>>;

export type Background =
  | { readonly kind: "colour"; readonly color: Color }
  | { readonly kind: "picture"; readonly rel: string; readonly past: Sides }
  | { readonly kind: "gradient"; readonly colors: readonly Color[] }
  | { readonly kind: "style"; readonly number: number }
  | { readonly kind: "pattern" }
  | { readonly kind: "other" };

const inside = (xml: string, name: string): string | null =>
  new RegExp(`<(?:\\w+:)?${name}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${name}>`, "u").exec(xml)?.[1] ?? null;

/** The background a part's XML declares; null where it declares none. */
export function backgroundIn(xml: string): Background | null {
  const bg = inside(xml, "bg");
  if (bg === null) return null;
  const rel = /<(?:\w+:)?blip\b[^>]*\br:embed="([^"]+)"/u.exec(bg)?.[1];
  if (rel !== undefined) {
    const rect = /<(?:\w+:)?fillRect\b[^>]*>/u.exec(bg)?.[0] ?? "";
    const side = (k: string): number => -Number(new RegExp(`\\b${k}="(-?\\d+)"`, "u").exec(rect)?.[1] ?? 0) / 100_000;
    return { kind: "picture", rel, past: { l: side("l"), t: side("t"), r: side("r"), b: side("b") } };
  }
  const stops = inside(bg, "gsLst");
  if (stops !== null)
    return { kind: "gradient", colors: [...stops.matchAll(/<(?:\w+:)?gs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?gs>/gu)].flatMap((m) => colorIn(m[1] ?? "") ?? []) };
  if (/<(?:\w+:)?pattFill\b/u.test(bg)) return { kind: "pattern" };
  const idx = Number(/<(?:\w+:)?bgRef\b[^>]*\bidx="(\d+)"/u.exec(bg)?.[1] ?? 0);
  if (idx > 1001) return { kind: "style", number: idx - 1000 };
  const color = colorIn(inside(bg, "solidFill") ?? inside(bg, "bgRef") ?? "");
  return color === null ? { kind: "other" } : { kind: "colour", color };
}
