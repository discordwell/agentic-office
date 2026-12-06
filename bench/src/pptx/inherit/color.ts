// A colour as drawn: tx1, bg1, tx2 and bg2 map through the slide's p:clrMapOvr, else its layout's, else the
// master's p:clrMap (dml-main.xsd CT_ColorMapping); a theme slot takes the theme's value; then the modifiers apply
// in order (ECMA-376 Part 1). The reference is kept as written, before the map.
import { hslToRgb } from "../reader/color.ts";
import type { ClrMap, ColorRead, Mod, ThemeRead } from "../reader/index.ts";

export interface EffectiveColor {
  /** The slot as written (tx1, accent1, phClr), or null for a hex, system or preset colour. */
  readonly ref: string | null;
  /** RRGGBB as drawn. */
  readonly rgb: string;
}

const MAPPED = new Set(["tx1", "bg1", "tx2", "bg2"]);
/** The four names a map gives when a deck's map leaves one out: the usual mapping (inferred). */
const USUAL: Readonly<Record<string, string>> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

/** The map a slide's colours use: the slide's override, else its layout's, else its master's. */
export function colorMap(maps: readonly (ClrMap | null | undefined)[]): ClrMap {
  for (const m of maps) if (m !== null && m !== undefined && Object.keys(m).length > 0) return m;
  return USUAL;
}

const toRgb = (hex: string): [number, number, number] => {
  const n = Number.parseInt(hex.padEnd(6, "0").slice(0, 6), 16);
  return [((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255];
};
const toHex = (c: readonly number[]): string =>
  c
    .map((v) =>
      Math.round(Math.max(0, Math.min(1, v)) * 255)
        .toString(16)
        .padStart(2, "0"),
    )
    .join("")
    .toUpperCase();

function rgbToHsl([r, g, b]: readonly number[]): [number, number, number] {
  const [rr, gg, bb] = [r ?? 0, g ?? 0, b ?? 0];
  const max = Math.max(rr, gg, bb);
  const min = Math.min(rr, gg, bb);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h =
    max === rr
      ? (gg - bb) / d + (gg < bb ? 6 : 0)
      : max === gg
        ? (bb - rr) / d + 2
        : (rr - gg) / d + 4;
  return [h / 6, s, l];
}

/** lumMod, lumOff, satMod, satOff, tint and shade, in order; alpha and the rest change no drawn hex here. */
export function applyMods(hex: string, mods: readonly Mod[]): string {
  let c = toRgb(hex);
  for (const m of mods) {
    const v = m.val / 100_000;
    if (m.name === "tint") c = c.map((x) => x * v + (1 - v)) as [number, number, number];
    else if (m.name === "shade") c = c.map((x) => x * v) as [number, number, number];
    else if (["lumMod", "lumOff", "satMod", "satOff"].includes(m.name)) {
      const [h, s, l] = rgbToHsl(c);
      const next: [number, number, number] =
        m.name === "lumMod"
          ? [h, s, l * v]
          : m.name === "lumOff"
            ? [h, s, l + v]
            : m.name === "satMod"
              ? [h, s * v, l]
              : [h, s + v, l];
      c = hslToRgb(next[0], Math.max(0, Math.min(1, next[1])), Math.max(0, Math.min(1, next[2])));
    }
  }
  return toHex(c);
}

export function resolveColor(
  color: ColorRead,
  map: ClrMap,
  theme: ThemeRead | null,
): EffectiveColor {
  if (color.kind === "rgb") return { ref: null, rgb: applyMods(color.rgb, color.mods) };
  if (color.kind === "system")
    return {
      ref: null,
      rgb: applyMods(color.lastClr ?? (color.name === "window" ? "FFFFFF" : "000000"), color.mods),
    };
  if (color.kind === "preset") return { ref: null, rgb: `prst:${color.name}` };
  const slot = MAPPED.has(color.slot)
    ? (map[color.slot] ?? USUAL[color.slot] ?? color.slot)
    : color.slot;
  const base = theme?.colors[slot];
  return {
    ref: color.slot,
    rgb: base === undefined ? `slot:${slot}` : applyMods(base, color.mods),
  };
}
