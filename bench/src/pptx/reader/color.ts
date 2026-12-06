// DrawingML colours and fills (ECMA-376 Part 1): a colour element with its modifiers in document order.
import type { ColorRead, FillRead, Mod } from "./model.ts";
import { at, int, kid, NS, type XElement } from "./xml.ts";
import { elements } from "../../reference/xml.ts";

const mods = (el: XElement): Mod[] =>
  elements(el)
    .filter((m) => m.uri === NS.a)
    .map((m) => ({ name: m.local, val: int(at(m, "val")) ?? 0 }));

/** The first colour choice inside `el` (EG_ColorChoice), or null. */
export function colorIn(el: XElement | undefined): ColorRead | null {
  if (el === undefined) return null;
  for (const c of elements(el)) {
    if (c.uri !== NS.a) continue;
    const m = mods(c);
    switch (c.local) {
      case "schemeClr":
        return { kind: "scheme", slot: at(c, "val") ?? "", mods: m };
      case "srgbClr":
        return { kind: "rgb", rgb: (at(c, "val") ?? "").toUpperCase(), mods: m };
      case "sysClr":
        return {
          kind: "system",
          name: at(c, "val") ?? "",
          lastClr: at(c, "lastClr")?.toUpperCase() ?? null,
          mods: m,
        };
      case "prstClr":
        return { kind: "preset", name: at(c, "val") ?? "", mods: m };
      case "scrgbClr":
        return { kind: "rgb", rgb: scrgb(c), mods: m };
      case "hslClr":
        return { kind: "rgb", rgb: hsl(c), mods: m };
    }
  }
  return null;
}

const hex = (v: number): string =>
  Math.round(Math.max(0, Math.min(1, v)) * 255)
    .toString(16)
    .padStart(2, "0")
    .toUpperCase();

/** a:scrgbClr's r, g and b are linear percentages; sRGB's transfer function gives the stored hex. */
function scrgb(c: XElement): string {
  const gamma = (x: number): number =>
    x <= 0.0031308 ? 12.92 * x : 1.055 * x ** (1 / 2.4) - 0.055;
  const ch = (n: string): string => hex(gamma((int(at(c, n)) ?? 0) / 100_000));
  return `${ch("r")}${ch("g")}${ch("b")}`;
}

/** a:hslClr: hue in 60,000ths of a degree, saturation and luminance in thousandths of a percent. */
function hsl(c: XElement): string {
  const [r, g, b] = hslToRgb(
    (int(at(c, "hue")) ?? 0) / 60_000 / 360,
    (int(at(c, "sat")) ?? 0) / 100_000,
    (int(at(c, "lum")) ?? 0) / 100_000,
  );
  return `${hex(r)}${hex(g)}${hex(b)}`;
}

export function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t0: number): number => {
    const t = t0 < 0 ? t0 + 1 : t0 > 1 ? t0 - 1 : t0;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
}

/** The fill a shape properties element states (EG_FillProperties), or undefined when it states none. */
export function fillIn(spPr: XElement | undefined): FillRead | undefined {
  if (spPr === undefined) return undefined;
  for (const c of elements(spPr)) {
    if (c.uri !== NS.a) continue;
    if (c.local === "noFill") return { kind: "none" };
    if (c.local === "solidFill") {
      const color = colorIn(c);
      return color === null ? { kind: "none" } : { kind: "solid", color };
    }
    if (c.local === "gradFill") return { kind: "gradient" };
    if (c.local === "blipFill") return { kind: "picture" };
    if (c.local === "pattFill") return { kind: "pattern" };
    if (c.local === "grpFill") return { kind: "group" };
  }
  return undefined;
}

/** Whether a:ln draws a line: false for a:noFill inside it, true for another fill, undefined when unstated. */
export function lineIn(spPr: XElement | undefined): boolean | undefined {
  const ln = kid(spPr, NS.a, "ln");
  if (ln === undefined) return undefined;
  const f = fillIn(ln);
  return f === undefined ? undefined : f.kind !== "none";
}
