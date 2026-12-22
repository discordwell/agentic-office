// DrawingML colours (ECMA-376 Part 1): a colour as the file names it, read with its modifiers in order, and drawn as
// RRGGBB through a theme and a colour map. The modifiers follow LibreOffice Impress's oox reader, which draws the
// renders: lum, sat and hue in HSL; tint and shade on gamma-2.3 linear RGB.
import type { ColorRef, ColorValue } from "@agentic-office/contracts";
import type { ThemeSlot } from "@agentic-office/types";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ColorMap, Fill } from "./model.ts";
import { PRESET_COLORS } from "./preset-colors.ts";
import { A, attr, int, isEl } from "./xml.ts";

const SLOTS: ReadonlySet<string> = new Set([
  "dk1",
  "dk2",
  "lt1",
  "lt2",
  "hlink",
  "folHlink",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "tx1",
  "bg1",
  "tx2",
  "bg2",
  "phClr",
]);

function hex6(v: string | undefined): string | null {
  const s = (v ?? "").trim().toUpperCase();
  return /^[0-9A-F]{6}$/u.test(s) ? s : null;
}

const pct = (v: number): number => Math.min(1, Math.max(0, v));
const toHex = (c: number): string =>
  Math.round(pct(c) * 255)
    .toString(16)
    .padStart(2, "0")
    .toUpperCase();

function modsOf(t: XmlTokens, el: number): string[] {
  return childElements(t, el).map((m) => `${localName(tagName(t, m))}=${attr(t, m, "val") ?? ""}`);
}

/** scRGB: linear components in 1000ths of a percent. */
function scrgb(t: XmlTokens, el: number): string {
  const lin = (name: string): number => (int(attr(t, el, name)) ?? 0) / 100_000;
  return [lin("r"), lin("g"), lin("b")].map((c) => toHex(gammaOut(c))).join("");
}

/** The colour that element el names, if it is one of DrawingML's six colour choices. */
export function readColor(t: XmlTokens, el: number): ColorValue | null {
  const name = localName(tagName(t, el));
  if (!isEl(t, el, name, A)) return null;
  const mods = modsOf(t, el);
  switch (name) {
    case "srgbClr":
      return { rgb: hex6(attr(t, el, "val")) ?? "000000", mods };
    case "schemeClr": {
      const v = attr(t, el, "val") ?? "";
      return SLOTS.has(v) ? { slot: v as ColorRef | "phClr", mods } : null;
    }
    case "sysClr":
      return { system: attr(t, el, "val") ?? "", lastClr: hex6(attr(t, el, "lastClr")) };
    case "prstClr":
      return { rgb: PRESET_COLORS.get(attr(t, el, "val") ?? "") ?? "000000", mods };
    case "scrgbClr":
      return { rgb: scrgb(t, el), mods };
    case "hslClr": {
      const h = (int(attr(t, el, "hue")) ?? 0) / 60_000;
      const s = (int(attr(t, el, "sat")) ?? 0) / 100_000;
      const l = (int(attr(t, el, "lum")) ?? 0) / 100_000;
      return { rgb: hslToHex(h, s, l), mods };
    }
    default:
      return null;
  }
}

/** The first colour child of el: a:solidFill's, a:fontRef's, a:buClr's. */
export function firstColor(t: XmlTokens, el: number): ColorValue | null {
  for (const c of childElements(t, el)) {
    const v = readColor(t, c);
    if (v !== null) return v;
  }
  return null;
}

/** The fill an element's children state: a shape's properties, a cell's, a table's or a table style's. */
export function fillIn(t: XmlTokens, el: number | undefined): Fill {
  if (el === undefined) return "inherited";
  for (const c of childElements(t, el)) {
    if (isEl(t, c, "noFill", A)) return "none";
    if (isEl(t, c, "solidFill", A)) return firstColor(t, c) ?? "inherited";
    if (isEl(t, c, "gradFill", A)) return "gradient";
    if (isEl(t, c, "blipFill", A)) return "picture";
    if (isEl(t, c, "pattFill", A)) return "pattern";
  }
  return "inherited";
}

export interface ColorContext {
  readonly theme: Readonly<Record<ThemeSlot, string>>;
  readonly map: ColorMap;
  /** What phClr stands for: the colour a style reference names. */
  readonly ph?: { readonly ref: ColorRef | null; readonly rgb: string };
}

/** A colour as a person sees it: the reference as written (null for a hex or system colour) and RRGGBB drawn. */
export function drawColor(
  v: ColorValue,
  ctx: ColorContext,
): { readonly ref: ColorRef | null; readonly rgb: string } {
  if ("system" in v)
    return { ref: null, rgb: v.lastClr ?? (v.system === "window" ? "FFFFFF" : "000000") };
  if ("rgb" in v) return { ref: null, rgb: applyMods(v.rgb, v.mods) };
  if (v.slot === "phClr")
    return { ref: ctx.ph?.ref ?? null, rgb: applyMods(ctx.ph?.rgb ?? "000000", v.mods) };
  const slot: ThemeSlot =
    v.slot in ctx.map ? ctx.map[v.slot as keyof ColorMap] : (v.slot as ThemeSlot);
  return { ref: v.slot, rgb: applyMods(ctx.theme[slot] ?? "000000", v.mods) };
}

/** How much of what is behind it a colour covers, 0 to 1, by its alpha. */
export function coverOf(v: ColorValue): number {
  if (!("mods" in v)) return 1;
  const alpha = v.mods.map((m) => /^alpha(?:Mod)?=(\d+)$/u.exec(m)?.[1]).filter((x) => x !== undefined);
  return alpha.reduce((n, x) => Math.min(1, (n * Number(x)) / 100_000), 1);
}

/** The colour a person sees where one that covers a share of what is behind it is drawn over another. */
export function blended(top: string, cover: number, below: string): string {
  const [a, b] = [hexToRgb(top), hexToRgb(below)];
  return a.map((x, i) => toHex(x * cover + (b[i] ?? 0) * (1 - cover))).join("");
}

// Gamma 2.3, as LibreOffice's oox Color converts to and from its linear "crgb" model.
const gammaIn = (c: number): number => Math.pow(c, 2.3);
const gammaOut = (c: number): number => Math.pow(pct(c), 1 / 2.3);

function hexToRgb(hex: string): [number, number, number] {
  return [0, 2, 4].map((k) => Number.parseInt(hex.slice(k, k + 2), 16) / 255) as [
    number,
    number,
    number,
  ];
}

function rgbToHsl([r, g, b]: readonly [number, number, number]): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h =
    max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h * 60, s, l];
}

function hue(p: number, q: number, t: number): number {
  const u = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
  if (u < 1 / 6) return p + (q - p) * 6 * u;
  if (u < 1 / 2) return q;
  if (u < 2 / 3) return p + (q - p) * (2 / 3 - u) * 6;
  return p;
}

function hslToHex(h: number, s: number, l: number): string {
  if (s === 0) return [l, l, l].map(toHex).join("");
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const k = (((h % 360) + 360) % 360) / 360;
  return [hue(p, q, k + 1 / 3), hue(p, q, k), hue(p, q, k - 1 / 3)].map(toHex).join("");
}

type Model =
  | { kind: "rgb"; c: [number, number, number] }
  | { kind: "hsl"; c: [number, number, number] };

function asHsl(m: Model): [number, number, number] {
  return m.kind === "hsl" ? m.c : rgbToHsl(m.c);
}
function asRgb(m: Model): [number, number, number] {
  return m.kind === "rgb" ? m.c : hexToRgb(hslToHex(...m.c));
}

function hslMod(m: Model, name: string, v: number): Model {
  const [h, s, l] = asHsl(m);
  const set: Readonly<Record<string, [number, number, number]>> = {
    lum: [h, s, pct(v)],
    lumMod: [h, s, pct(l * v)],
    lumOff: [h, s, pct(l + v)],
    sat: [h, pct(v), l],
    satMod: [h, pct(s * v), l],
    satOff: [h, pct(s + v), l],
    hue: [(v * 100_000) / 60_000, s, l],
    hueMod: [h * v, s, l],
    hueOff: [h + (v * 100_000) / 60_000, s, l],
  };
  return { kind: "hsl", c: set[name] ?? [h, s, l] };
}

function linearMod(m: Model, name: string, v: number): Model {
  const lin = asRgb(m).map(gammaIn) as [number, number, number];
  const out = lin.map((c) => (name === "shade" ? c * v : 1 - (1 - c) * v));
  return { kind: "rgb", c: out.map(gammaOut) as [number, number, number] };
}

/** The modifiers in their written order; alpha and the others that change no RGB are kept and skipped here. */
export function applyMods(hex: string, mods: readonly string[]): string {
  let m: Model = { kind: "rgb", c: hexToRgb(hex) };
  for (const mod of mods) {
    const [name = "", raw = "0"] = mod.split("=");
    const v = Number.parseInt(raw, 10) / 100_000;
    if (!Number.isFinite(v)) continue;
    if (name === "tint" || name === "shade") m = linearMod(m, name, v);
    else if (/^(lum|sat|hue)(Mod|Off)?$/u.test(name)) m = hslMod(m, name, v);
    else if (name === "comp") m = hslMod(m, "hueOff", 10_800_000 / 100_000);
    else if (name === "inv")
      m = { kind: "rgb", c: asRgb(m).map((c) => 1 - c) as [number, number, number] };
    else if (name === "gray") {
      const [r, g, b] = asRgb(m);
      const y = 0.299 * r + 0.587 * g + 0.114 * b;
      m = { kind: "rgb", c: [y, y, y] };
    }
  }
  return asRgb(m).map(toHex).join("");
}
