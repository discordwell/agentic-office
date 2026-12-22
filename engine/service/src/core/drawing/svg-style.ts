// How an SVG element is drawn: its presentation attributes, those its `style` gives over them, and those it takes from
// the elements round it. A colour is a theme colour by name, `fill="accent1"`, six or three hex digits, a CSS colour's
// name or rgb(); a gradient is drawn in its first stop's colour. A colour no form reads is named, and drawn as none said.
import { PRESET_COLORS } from "../pml/preset-colors.ts";
import type { Ink, Stroke } from "./model.ts";
import type { SvgNode } from "./svg-markup.ts";

export interface Style {
  /** Undefined: no fill said, which draws a shape in the text's colour and words in what reads there. */
  readonly fill: Ink["color"] | null | undefined;
  readonly fillAlpha: number;
  readonly stroke: Ink["color"] | null;
  readonly strokeAlpha: number;
  readonly width: number;
  readonly dash: readonly number[];
  /** How far into its dashes the line begins. */
  readonly dashFrom: number;
  readonly round: boolean;
  readonly heads: Stroke["heads"];
  /** The elements' own opacity, multiplied down the tree. */
  readonly alpha: number;
  readonly color: Ink["color"];
  readonly size: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly align: "start" | "middle" | "end";
  /** Where the words' `y` stands on them. */
  readonly base: "alphabetic" | "middle" | "top" | "bottom";
}

export const PLAIN: Style = {
  fill: undefined,
  fillAlpha: 1,
  stroke: null,
  strokeAlpha: 1,
  width: 1,
  dash: [],
  dashFrom: 0,
  round: false,
  heads: { start: false, end: false },
  alpha: 1,
  color: { ref: "tx1" },
  size: 16,
  bold: false,
  italic: false,
  align: "start",
  base: "alphabetic",
};

const THEME = /^(?:accent[1-6]|tx[12]|bg[12]|dk[12]|lt[12]|hlink|folHlink)$/u;
const LENGTH = /^([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)(px|pt|em|rem|in|cm|mm|%)?$/iu;
/** A unit of the drawing is a point, as a pixel typed in it is. */
const UNIT: Readonly<Record<string, number>> = { px: 1, pt: 1, in: 72, cm: 72 / 2.54, mm: 7.2 / 2.54, rem: 16 };

/** A length in the drawing's units; `whole`: what a percentage is of. Null for no number. */
export function lengthOf(s: string | undefined, whole = 0, size = 16): number | null {
  const m = LENGTH.exec((s ?? "").trim());
  if (m === null) return null;
  const [n, unit] = [Number(m[1]), (m[2] ?? "px").toLowerCase()];
  if (!Number.isFinite(n)) return null;
  if (unit === "%") return (n * whole) / 100;
  return n * (unit === "em" ? size : (UNIT[unit] ?? 1));
}

const hex2 = (n: number): string =>
  Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, "0").toUpperCase();

/** A colour as typed with what it covers; null where it names none. */
export function colourOf(typed: string): Ink | null {
  const s = typed.trim().replace(/^var\(--(\w+)\)$/u, "$1");
  if (THEME.test(s)) return { color: { ref: s }, alpha: 1 };
  const hex = /^#?([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/iu.exec(s)?.[1];
  if (hex !== undefined && (s.startsWith("#") || hex.length === 6)) {
    const full = hex.length < 6 ? [...hex].map((c) => c + c).join("") : hex;
    const alpha = full.length === 8 ? Number.parseInt(full.slice(6), 16) / 255 : 1;
    return { color: { rgb: full.slice(0, 6).toUpperCase() }, alpha };
  }
  const rgb = /^rgba?\(([^)]+)\)$/iu.exec(s)?.[1]?.split(/[\s,/]+/u).filter((x) => x !== "");
  if (rgb !== undefined && rgb.length >= 3) {
    const of = (x: string | undefined, whole: number): number => lengthOf(x, whole) ?? 0;
    const alpha = rgb[3] === undefined ? 1 : of(rgb[3], 1);
    return { color: { rgb: rgb.slice(0, 3).map((x) => hex2(of(x, 255))).join("") }, alpha };
  }
  const named = /^[a-z]+$/iu.test(s) ? PRESET_COLORS.get(s.toLowerCase()) : undefined;
  return named === undefined ? null : { color: { rgb: named }, alpha: 1 };
}

export interface StyleKit {
  /** The drawing's elements by their id. */
  readonly byId: ReadonlyMap<string, SvgNode>;
  readonly say: (line: number, what: string) => void;
}

/** An element's attributes, those of its `style` over the others. */
export function declared(n: SvgNode): ReadonlyMap<string, string> {
  const style = n.attributes.get("style");
  if (style === undefined) return n.attributes;
  const own = style.split(";").flatMap((d) => {
    const k = d.indexOf(":");
    return k < 0 ? [] : [[d.slice(0, k).trim(), d.slice(k + 1).replace(/!important/u, "").trim()] as const];
  });
  return new Map([...n.attributes, ...own]);
}

/** The id a `url(#id)` or `#id` names; null for none, or for anything outside the drawing. */
export const idOf = (s: string | undefined): string | null =>
  /^(?:url\(\s*["']?)?#([^"')\s]+)["']?\s*\)?$/u.exec((s ?? "").trim())?.[1] ?? null;

type Paint = { readonly color: Ink["color"] | null; readonly alpha: number };

/** The first stop's colour of the gradient an element names. */
function gradientOf(k: StyleKit, n: SvgNode, id: string): Paint | null {
  const g = k.byId.get(id);
  const stops = (x: SvgNode | undefined): SvgNode[] =>
    (x?.children ?? []).filter((c): c is SvgNode => typeof c !== "string" && c.name === "stop");
  const from = stops(g)[0] ?? stops(k.byId.get(idOf(g?.attributes.get("href")) ?? ""))[0];
  const ink = from === undefined ? null : colourOf(declared(from).get("stop-color") ?? "");
  if (g === undefined || ink === null) return null;
  k.say(n.line, `its ${g.name === "pattern" ? "pattern" : "gradient"} is drawn as one colour, its first`);
  return { color: ink.color, alpha: ink.alpha };
}

/** A `fill` or `stroke` as typed; undefined where it says none a drawing takes, which is named. */
function paintOf(k: StyleKit, n: SvgNode, key: string, typed: string, color: Ink["color"]): Paint | undefined {
  const s = typed.trim();
  if (s === "none" || s === "transparent") return { color: null, alpha: 1 };
  if (s === "currentColor") return { color, alpha: 1 };
  const id = /^url\(/u.test(s) ? idOf(s) : null;
  const ink = id === null ? colourOf(s) : gradientOf(k, n, id);
  if (ink !== null) return ink;
  k.say(n.line, `${key}="${s}" is no colour it takes: write a theme colour, \`accent1\`, or hex, \`#1F6F5B\``);
  return undefined;
}

const share = (s: string | undefined, was: number): number => {
  const n = lengthOf(s, 1);
  return n === null ? was : Math.max(0, Math.min(1, n));
};

const BASES: Readonly<Record<string, Style["base"]>> = {
  middle: "middle",
  central: "middle",
  hanging: "top",
  "text-before-edge": "top",
  "text-top": "top",
  "text-after-edge": "bottom",
  "text-bottom": "bottom",
  auto: "alphabetic",
  alphabetic: "alphabetic",
  baseline: "alphabetic",
};
const ALIGNS: Readonly<Record<string, Style["align"]>> = { start: "start", middle: "middle", end: "end", center: "middle", left: "start", right: "end" };

/** The words' half of a style: their size, weight, slant and where they stand from their point. */
function wordStyle(a: ReadonlyMap<string, string>, up: Style): Pick<Style, "size" | "bold" | "italic" | "align" | "base"> {
  const weight = a.get("font-weight");
  const slant = a.get("font-style");
  const base = a.get("dominant-baseline") ?? a.get("alignment-baseline") ?? "";
  return {
    size: lengthOf(a.get("font-size"), up.size, up.size) ?? up.size,
    bold: weight === undefined ? up.bold : weight === "bold" || weight === "bolder" || Number(weight) >= 600,
    italic: slant === undefined ? up.italic : slant === "italic" || slant === "oblique",
    align: ALIGNS[a.get("text-anchor") ?? ""] ?? up.align,
    base: BASES[base] ?? up.base,
  };
}

/** The line's half of a style: its width, dashes, ends and arrowheads. */
function lineStyle(a: ReadonlyMap<string, string>, up: Style): Pick<Style, "width" | "dash" | "dashFrom" | "round" | "heads"> {
  const dash = a.get("stroke-dasharray");
  const cap = a.get("stroke-linecap");
  const head = (key: string, was: boolean): boolean => {
    const v = a.get(key) ?? a.get("marker");
    return v === undefined ? was : v !== "none";
  };
  return {
    width: lengthOf(a.get("stroke-width"), 100) ?? up.width,
    dash: dash === undefined ? up.dash : dash.split(/[\s,]+/u).flatMap((x) => Math.max(0, lengthOf(x) ?? 0)),
    dashFrom: lengthOf(a.get("stroke-dashoffset")) ?? up.dashFrom,
    round: cap === undefined ? up.round : cap === "round",
    heads: { start: head("marker-start", up.heads.start), end: head("marker-end", up.heads.end) },
  };
}

/** What an element is drawn with: its own style over the one round it. */
export function styleOf(k: StyleKit, n: SvgNode, up: Style): Style {
  const a = declared(n);
  const own = a.get("color");
  const color = own === undefined ? up.color : (paintOf(k, n, "color", own, up.color)?.color ?? up.color);
  const paint = (key: "fill" | "stroke"): Paint | undefined => {
    const typed = a.get(key);
    return typed === undefined || typed === "inherit" ? undefined : paintOf(k, n, key, typed, color);
  };
  const [fill, stroke] = [paint("fill"), paint("stroke")];
  return {
    fill: fill === undefined ? up.fill : fill.color,
    fillAlpha: share(a.get("fill-opacity"), up.fillAlpha) * (fill?.alpha ?? 1),
    stroke: stroke === undefined ? up.stroke : stroke.color,
    strokeAlpha: share(a.get("stroke-opacity"), up.strokeAlpha) * (stroke?.alpha ?? 1),
    alpha: up.alpha * share(a.get("opacity"), 1),
    color,
    ...lineStyle(a, up),
    ...wordStyle(a, up),
  };
}

/** Whether an element is not to be seen at all. */
export function unseen(n: SvgNode): boolean {
  const a = declared(n);
  return a.get("display") === "none" || a.get("visibility") === "hidden";
}

export function fillInk(s: Style): Ink | null {
  if (s.fill === null) return null;
  return { color: s.fill ?? { ref: "tx1" }, alpha: s.fillAlpha * s.alpha };
}

/** The line an element is drawn with, `k` times as wide as typed; null for none. */
export function strokeOf(s: Style, k: number): Stroke | null {
  if (s.stroke === null || s.width <= 0) return null;
  return {
    ink: { color: s.stroke, alpha: s.strokeAlpha * s.alpha },
    width: s.width * k,
    dash: s.dash.map((d) => d * k),
    round: s.round,
    heads: s.heads,
  };
}
