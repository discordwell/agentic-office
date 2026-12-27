// The colour a gradient fill has at a point of the slide (ECMA-376 Part 1, 20.1.8.33): along a line at its angle, or
// outward from a rectangle within its frame. Programs draw some of it each their own way, a slanting line on a frame
// that is no square, a circle in one, and the colours midway between two stops, so a point has every colour that one of
// them may give it. A form not read here, or a stop that lets something behind it through, gives none at all.
import { colorIn } from "@agentic-office/service/ao/deck";
import { coverOf, drawColor, type ColorContext, type PieceModel } from "@agentic-office/service/core/pml";
import type { Box } from "@agentic-office/types";

/** The colours a gradient may have at a point of the slide. */
export type ColoursAt = (x: number, y: number) => readonly string[];

/** How far along its stops, 0 to 1, a point of its frame lies, given as shares of the frame, in each way of drawing. */
type Along = (u: number, v: number) => readonly number[];

interface Stop {
  readonly at: number;
  readonly rgb: string;
}
interface Sheer extends Stop {
  readonly cover: number;
}

const WHOLE = 100_000;
/** The angles of a line that runs straight down and straight up, in sixty thousandths of a degree. */
const DOWN = 5_400_000;
const UP = 16_200_000;
const clamp = (v: number): number => Math.min(1, Math.max(0, v));
const attrOf = (tag: string, name: string): number => Number(new RegExp(`\\b${name}="(-?\\d+)"`, "u").exec(tag)?.[1] ?? 0);

/** The stops in their order, each with how much of what is behind it shows not; null where one is not read. */
function sheerStops(xml: string, colors: ColorContext): Sheer[] | null {
  const out: Sheer[] = [];
  for (const [, tag = "", body = ""] of xml.matchAll(/<(?:\w+:)?gs\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?gs>/gu)) {
    const color = colorIn(body);
    if (color === null) return null;
    out.push({ at: attrOf(tag, "pos") / WHOLE, rgb: drawColor(color, colors).rgb, cover: coverOf(color) });
  }
  return out.length < 2 ? null : out.sort((a, b) => a.at - b.at);
}
function stopsOf(xml: string, colors: ColorContext): Stop[] | null {
  const stops = sheerStops(xml, colors);
  return stops?.every((s) => s.cover === 1) === true ? stops : null;
}

/** Along a line at `angle`, clockwise from the right, whose ends lie where the frame `w` by `h` ends. */
function onLine(angle: number, w: number, h: number): (u: number, v: number) => number {
  const [c, s] = [Math.cos(angle), Math.sin(angle)];
  const long = Math.abs(w * c) + Math.abs(h * s);
  return (u, v) => clamp(((u - 0.5) * w * c + (v - 0.5) * h * s) / long + 0.5);
}

/** Outward from the rectangle `to`, or from its middle as a circle or an oval that reaches the farthest corner. */
function outward(form: string, to: string, { w, h }: Box): Along {
  const [l, t, r, b] = (["l", "t", "r", "b"] as const).map((k) => attrOf(to, k) / WHOLE) as [number, number, number, number];
  const past = (v: number, lo: number, hi: number): number => (v < lo ? (lo - v) / lo : v > 1 - hi ? (v - 1 + hi) / hi : 0);
  if (form !== "circle") return (u, v) => [clamp(Math.max(past(u, l, r), past(v, t, b)))];
  const [x, y] = [(l + 1 - r) / 2, (t + 1 - b) / 2];
  const from = (a: number, c: number) => (u: number, v: number): number => Math.hypot((u - x) * a, (v - y) * c);
  return (u, v) => [from(w, h), from(1, 1)].map((far) => clamp(far(u, v) / Math.max(...[0, 1].flatMap((i) => [0, 1].map((j) => far(i, j))))));
}

function alongOf(xml: string, box: Box): Along | null {
  const line = /<(?:\w+:)?lin\b[^>]*>/u.exec(xml)?.[0];
  if (line !== undefined) {
    const angle = ((attrOf(line, "ang") / 60_000) * Math.PI) / 180;
    const ways = [onLine(angle, box.w, box.h), onLine(angle, 1, 1)];
    return (u, v) => ways.map((way) => way(u, v));
  }
  const form = /<(?:\w+:)?path\b[^>]*\bpath="(circle|rect)"/u.exec(xml)?.[1];
  return form === undefined ? null : outward(form, /<(?:\w+:)?fillToRect\b[^>]*>/u.exec(xml)?.[0] ?? "", box);
}

/** Two colours mixed, by their values and by their light. */
function mixed(a: string, b: string, share: number): string[] {
  const parts = [0, 2, 4].map((i) => [Number.parseInt(a.slice(i, i + 2), 16), Number.parseInt(b.slice(i, i + 2), 16)] as const);
  return [1, 2.2].map((power) =>
    parts.map(([p, q]) => Math.round((p ** power * (1 - share) + q ** power * share) ** (1 / power)).toString(16).padStart(2, "0").toUpperCase()).join(""),
  );
}

function colourAt(stops: readonly Stop[], along: number): string[] {
  const next = stops.findIndex((s) => s.at >= along);
  const [a, b] = [stops[next < 0 ? stops.length - 1 : Math.max(0, next - 1)], stops[next < 0 ? stops.length - 1 : next]];
  if (a === undefined || b === undefined) return [];
  return b.at <= a.at ? [b.rgb] : mixed(a.rgb, b.rgb, clamp((along - a.at) / (b.at - a.at)));
}

/** The colours of the first gradient fill in `xml`, drawn in `box`; null where there is none, or it is not read here. */
function gradientAt(xml: string, box: Box, colors: ColorContext): ColoursAt | null {
  const fill = /<(?:\w+:)?gradFill\b[\s\S]*?<\/(?:\w+:)?gradFill>/u.exec(xml)?.[0] ?? "";
  if (/\bshadeToTitle="(?:1|true)"/u.test(xml) || /<(?:\w+:)?tileRect\b[^>]*="-?[1-9]/u.test(fill)) return null;
  const [stops, along] = [stopsOf(fill, colors), alongOf(fill, box)];
  if (stops === null || along === null || box.w <= 0 || box.h <= 0) return null;
  return (x, y) => [...new Set(along(clamp((x - box.x) / box.w), clamp((y - box.y) / box.h)).flatMap((share) => colourAt(stops, share)))];
}

const ownFill = (xml: string, { src }: PieceModel): string => /<(?:\w+:)?spPr\b[\s\S]*?<\/(?:\w+:)?spPr>/u.exec(xml.slice(src.from, src.to))?.[0] ?? "";
/** The colours a shape's own gradient may have along its foot: one, where it stands upright and runs straight up or down; none where they are not read. */
export function atFoot(xml: string, p: PieceModel, colors: ColorContext): readonly Pick<Sheer, "rgb" | "cover">[] {
  const fill = /<(?:\w+:)?gradFill\b[\s\S]*?<\/(?:\w+:)?gradFill>/u.exec(ownFill(xml, p))?.[0] ?? "";
  const line = /<(?:\w+:)?lin\b[^>]*>/u.exec(fill)?.[0] ?? "";
  const stops = sheerStops(fill, colors) ?? [];
  const isUpright = p.rotation === 0 && !p.flipH && !p.flipV;
  return isUpright && attrOf(line, "ang") === DOWN ? stops.slice(-1) : isUpright && attrOf(line, "ang") === UP ? stops.slice(0, 1) : stops;
}

/** The colours of the background that a slide, layout or master states, of its own or as the style of its `theme` it names. */
export function backgroundAt(xml: string, theme: string, box: Box, colors: ColorContext): ColoursAt | null {
  const bg = /<(?:\w+:)?bg>([\s\S]*?)<\/(?:\w+:)?bg>/u.exec(xml)?.[1] ?? "";
  const [, number, slot] = /<(?:\w+:)?bgRef\b[^>]*\bidx="1(\d{3})"[^>]*>\s*<(?:\w+:)?schemeClr val="(\w+)"\s*\/>/u.exec(bg) ?? [];
  if (number === undefined || slot === undefined) return gradientAt(bg, box, colors);
  const styles = /<(?:\w+:)?bgFillStyleLst>([\s\S]*?)<\/(?:\w+:)?bgFillStyleLst>/u.exec(theme)?.[1] ?? "";
  const style = [...styles.matchAll(/<((?:\w+:)?(?:solid|grad|blip|patt)Fill)\b[\s\S]*?<\/\1>/gu)][Number(number) - 1]?.[0] ?? "";
  return gradientAt(style.replaceAll('val="phClr"', `val="${slot}"`), box, colors);
}

/** The colours of the gradient that a shape of the part `xml` states for itself, upright in `box`; null of any other. */
export function shapeAt(xml: string, p: PieceModel, box: Box, colors: ColorContext): ColoursAt | null {
  if (p.fill !== "gradient" || p.rotation !== 0 || p.flipH || p.flipV) return null;
  return gradientAt(ownFill(xml, p), box, colors);
}
