// An SVG's `text` as the lines a person reads: a `tspan` with a place of its own starts a line, any other is words of
// the line in their own look; lines that start at one point are one text, others a text each.
import type { Affine } from "../fit/geometry.ts";
import type { DrawnText, Measure, Run, WordLine } from "./model.ts";
import type { SvgNode } from "./svg-markup.ts";
import { fillInk, lengthOf, styleOf, unseen, type Style, type StyleKit } from "./svg-style.ts";
import { placed, tallOf } from "./svg-transform.ts";

/** A single line's height over its size, as PowerPoint sets it. */
export const LINE_EM = 1.2;

export interface WordKit extends StyleKit {
  readonly measure: Measure;
  /** How far over the line its words stand at size 1. */
  readonly ascent: number;
}

interface Typed {
  readonly x: number;
  readonly y: number;
  readonly runs: { readonly text: string; readonly style: Style }[];
}

const first = (s: string | undefined, whole: number, size: number): number | null =>
  lengthOf((s ?? "").trim().split(/[\s,]+/u)[0], whole, size);

/** Whether a `tspan` starts a line of its own: it says where it stands, or goes down by most of a line. */
function startsLine(n: SvgNode, s: Style): boolean {
  if (n.attributes.has("x") || n.attributes.has("y")) return true;
  return Math.abs(first(n.attributes.get("dy"), 0, s.size) ?? 0) >= s.size * 0.8;
}

function typedLines(k: WordKit, n: SvgNode, style: Style): Typed[] {
  const lines: Typed[] = [];
  const at = (x: SvgNode, s: Style, from: { x: number; y: number }): { x: number; y: number } => ({
    x: (first(x.attributes.get("x"), 0, s.size) ?? from.x) + (first(x.attributes.get("dx"), 0, s.size) ?? 0),
    y: (first(x.attributes.get("y"), 0, s.size) ?? from.y) + (first(x.attributes.get("dy"), 0, s.size) ?? 0),
  });
  const walk = (x: SvgNode, s: Style): void => {
    for (const c of x.children) {
      if (typeof c === "string") {
        lines.at(-1)?.runs.push({ text: c.replace(/\s+/gu, " "), style: s });
        continue;
      }
      if (unseen(c) || c.name === "title" || c.name === "desc") continue;
      const own = styleOf(k, c, s);
      const here = lines.at(-1) ?? { x: 0, y: 0 };
      if (startsLine(c, own)) lines.push({ ...at(c, own, here), runs: [] });
      walk(c, own);
    }
  };
  lines.push({ ...at(n, style, { x: 0, y: 0 }), runs: [] });
  walk(n, style);
  return lines.flatMap((l) => {
    const runs = trimmed(l.runs);
    return runs.length === 0 ? [] : [{ ...l, runs }];
  });
}

/** A line's runs with no blank at its ends and one between two of them. */
function trimmed(runs: Typed["runs"]): Typed["runs"] {
  const out: Typed["runs"] = [];
  for (const r of runs) {
    const text = out.length === 0 || out.at(-1)?.text.endsWith(" ") === true ? r.text.trimStart() : r.text;
    if (text !== "") out.push({ ...r, text });
  }
  const last = out.at(-1);
  if (last === undefined) return out;
  const text = last.text.trimEnd();
  return text === "" ? out.slice(0, -1) : [...out.slice(0, -1), { ...last, text }];
}

export const sizeOf = (l: Pick<WordLine, "runs">): number => Math.max(...l.runs.map((r) => r.size));

/** From one line's foot to the next's, set single, by their sizes. */
export const pitchOf = (ascent: number, above: number, below: number): number =>
  (LINE_EM - ascent) * above + ascent * below;

const runOf = (r: Typed["runs"][number], tall: number): Run => ({
  text: r.text,
  size: r.style.size * tall,
  bold: r.style.bold,
  italic: r.style.italic,
  ink: r.style.fill === undefined ? null : fillInk(r.style),
});

/** How far under the point a line's `y` gives its foot stands. */
function footOf(base: Style["base"], ascent: number, size: number): number {
  if (base === "middle") return size * 0.35;
  if (base === "top") return size * ascent;
  return base === "bottom" ? -size * (LINE_EM - ascent) : 0;
}

/** The lines that start at one point, as one text in the drawing. */
function textOf(k: WordKit, n: SvgNode, lines: readonly Typed[], m: Affine, name: string | null): DrawnText {
  const [top] = lines;
  const style = top?.runs[0]?.style;
  const align = style?.align ?? "start";
  const sizes = lines.map((l) => Math.max(...l.runs.map((r) => r.style.size)));
  const widths = lines.map((l) =>
    l.runs.reduce((w, r) => w + k.measure({ text: r.text, size: r.style.size, bold: r.style.bold, italic: r.style.italic }), 0),
  );
  const tall = tallOf(m);
  const words: WordLine[] = lines.map((l, i) => {
    const above = lines[i - 1];
    const pitch = pitchOf(k.ascent, sizes[i - 1] ?? 0, sizes[i] ?? 0);
    return {
      runs: l.runs.map((r) => runOf(r, tall)),
      lead: above === undefined ? 0 : (l.y - above.y - pitch) * tall,
    };
  });
  const w = Math.max(...widths);
  const x = (top?.x ?? 0) - (align === "start" ? 0 : align === "middle" ? w / 2 : w);
  const foot = (top?.y ?? 0) + footOf(style?.base ?? "alphabetic", k.ascent, sizes[0] ?? 0);
  const h = sizes.reduce((s, z) => s + z * LINE_EM, 0) + words.reduce((s, l) => s + l.lead, 0) / (tall || 1);
  const at = placed(m, { x, y: foot - k.ascent * (sizes[0] ?? 0), w, h });
  return { kind: "text", name, line: n.line, at, align, words, on: null };
}

/** A `text` element's texts, each the lines that start at one point. */
export function textsOf(k: WordKit, n: SvgNode, style: Style, m: Affine, name: string | null): DrawnText[] {
  const sets: Typed[][] = [];
  for (const l of typedLines(k, n, style)) {
    const set = sets.at(-1);
    const above = set?.at(-1);
    if (set !== undefined && above !== undefined && Math.abs(above.x - l.x) < 0.01 && l.y > above.y) set.push(l);
    else sets.push([l]);
  }
  return sets.map((lines) => textOf(k, n, lines, m, name));
}
