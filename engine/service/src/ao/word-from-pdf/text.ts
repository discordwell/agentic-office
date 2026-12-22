// A unit's words as inline tokens, and the faces its spans are drawn in. A paragraph's lines join with one space, or
// with none after a hyphen or a dash at a line's end (seams.ts). Words set bold or italic against their unit's own
// face keep that mark.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import type { PdfModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { cutInTwo } from "../book-from-pdf/cut.ts";
import { leftOpen, seamOf, type Seam } from "./seams.ts";
import type { Face } from "./types.ts";

const ITALIC = /italic|oblique/iu;

/** A font's family from its PDF name, its subset prefix and its weight or slant after "-" or "," left out. */
export function familyOf(baseFont: string): string {
  const bare = baseFont.replace(/^[A-Z]{6}\+/u, "");
  const family = bare.split(/[-,]/u)[0] ?? bare;
  return family
    .replace(/(?:MT|PS)$/u, "")
    .replace(/([a-z])([A-Z])/gu, "$1 $2")
    .replace(/^Deja Vu\b/u, "DejaVu")
    .trim();
}

/** What a face is read from: a span, or the first letter of a line the PDF marks as its page's furniture. */
export type Drawn = Pick<TextSpan, "font" | "size" | "bold" | "color">;

/** Each span's face, its font named by family. */
export function faceReader(model: PdfModel): (s: Drawn) => Face {
  const names = new Map([...model.fonts].map(([ref, f]) => [ref, f.baseFont]));
  return (s) => {
    const base = s.font === null ? "" : (names.get(s.font) ?? "");
    return {
      font: base === "" ? "" : familyOf(base),
      size: Math.round(s.size * 2) / 2,
      bold: s.bold,
      italic: ITALIC.test(base),
      color: s.color.replace(/^#/u, "").toUpperCase(),
    };
  };
}

const faceKey = (f: Face): string => `${f.font}|${f.size}|${f.bold}|${f.italic}|${f.color}`;

/** The face most of the lines' characters are drawn in. */
export function mainFace(lines: readonly TextLine[], face: (s: TextSpan) => Face): Face | null {
  const counts = new Map<string, { face: Face; n: number }>();
  for (const l of lines)
    for (const s of l.spans) {
      const f = face(s);
      const k = faceKey(f);
      const had = counts.get(k);
      counts.set(k, { face: f, n: (had?.n ?? 0) + s.text.replace(/\s/gu, "").length });
    }
  return [...counts.values()].sort((a, b) => b.n - a.n)[0]?.face ?? null;
}

/** Text tokens with marks, a run of one marking kept as one token, with the spaces between its words. */
class Tokens {
  readonly out: InlineToken[] = [];
  push(text: string, marks: readonly Mark[]): void {
    const [prior, space] = this.out.slice(-2);
    if (space?.t === "text" && prior?.t === "text" && space.text.trim() === "" && prior.marks.join() === marks.join())
      this.out.splice(-2, 2, { ...prior, text: prior.text + space.text });
    const last = this.out.at(-1);
    if (last?.t === "text" && last.marks.join() === marks.join())
      this.out[this.out.length - 1] = { ...last, text: last.text + text };
    else this.out.push({ t: "text", text, marks });
  }
}

/** The mark of a span set smaller than its line's words and off their baseline: a superscript's or a subscript's. */
function scriptMark(span: TextSpan, size: number): readonly Mark[] {
  if (span.size > 0.9 * size || Math.abs(span.rise) < 0.08 * size) return [];
  return span.rise > 0 ? ["sup"] : ["sub"];
}

/**
 * A line's words from character `cut` to before `end`, each span's against `own`: bold or italic where the unit's own
 * face is not. The line's text spaces its words; the spans hold its characters in the same order. The characters a box
 * drawn over them hides are left out, as no reader of the page sees them.
 */
function lineTokens(
  line: TextLine,
  cut: number,
  own: Face,
  face: (s: TextSpan) => Face,
  end = line.text.length,
): Tokens {
  const t = new Tokens();
  const text = line.text;
  const hidden = (k: number): boolean => line.covered.some((c) => k >= c.from && k < c.to);
  const spaced = (): boolean => {
    const last = t.out.at(-1);
    return last === undefined || (last.t === "text" && /\s$/u.test(last.text));
  };
  // What is seen on each side of hidden characters is parted by one space, never joined into one word or two spaces.
  let gap = false;
  const seen = (k: number): boolean => {
    if (k < cut || k >= end) return false;
    if (hidden(k)) gap = true;
    else if (/\s/u.test(text[k] ?? "")) return !spaced();
    else if (gap && !spaced()) t.push(" ", []);
    if (!hidden(k)) gap = false;
    return !hidden(k);
  };
  let i = 0;
  const size = Math.max(...line.spans.map((s) => s.size));
  for (const span of line.spans) {
    const f = face(span);
    const marks: Mark[] = [
      ...(f.bold && !own.bold ? (["b"] as const) : []),
      ...(f.italic && !own.italic ? (["i"] as const) : []),
      ...scriptMark(span, size),
    ];
    for (const ch of span.text) {
      while (i < text.length && text[i] !== ch && /\s/u.test(text[i] ?? "")) {
        if (seen(i)) t.push(" ", []);
        i++;
      }
      if (text[i] !== ch) continue;
      if (seen(i)) t.push(ch, /\s/u.test(ch) ? [] : marks);
      i++;
    }
  }
  for (; i < text.length; i++) if (seen(i)) t.push(text[i] ?? "", []);
  return t;
}

/** The tokens' words without their marks. */
export function plainText(tokens: readonly InlineToken[]): string {
  return tokens.map((t) => (t.t === "text" ? t.text : "")).join("");
}

/** Tokens `b` after `a` as one paragraph's words: a space between, or none after a hyphen or a dash (seams.ts). */
export function joined(a: readonly InlineToken[], b: readonly InlineToken[], how?: Seam): InlineToken[] {
  const head = trimmed(a);
  const tail = trimmed(b);
  const end = plainText(head);
  const next = plainText(tail);
  if (end === "") return tail;
  if (next === "") return head;
  const seam = how ?? seamOf(end, next);
  const out = new Tokens();
  for (const t of seam === "open" ? leftOpen(head) : head) if (t.t === "text") out.push(t.text, t.marks);
  if (seam === "apart") out.push(" ", []);
  for (const t of tail) if (t.t === "text") out.push(t.text, t.marks);
  return out.out;
}

/** A unit's lines as one paragraph's tokens, the first line from character `cut`. */
export function unitTokens(
  lines: readonly TextLine[],
  cut: number,
  own: Face,
  face: (s: TextSpan) => Face,
): InlineToken[] {
  let out: InlineToken[] = [];
  lines.forEach((l, k) => {
    out = joined(out, lineTokens(l, k === 0 ? cut : 0, own, face).out);
  });
  return trimmed(out);
}

/** A part of a line: its characters from `from` to before `to`. */
export interface LinePart {
  readonly line: TextLine;
  readonly from: number;
  readonly to: number;
}

/** A cell's words as parts of their lines, a part a run of one line's words. */
export function partsOf(words: readonly LinePart[]): LinePart[] {
  const out: LinePart[] = [];
  for (const w of words) {
    const last = out.at(-1);
    if (last !== undefined && last.line === w.line && last.to <= w.from) out[out.length - 1] = { ...last, to: w.to };
    else out.push({ line: w.line, from: w.from, to: w.to });
  }
  return out;
}

/** A cell's words and those of its next line: a figure its cell was too narrow for is one again. */
export const goingOn = (a: readonly InlineToken[], b: readonly InlineToken[]): InlineToken[] =>
  cutInTwo(plainText(a).trim(), plainText(b).trim()) ? joined(a, b, "on") : joined(a, b);

/** The parts of lines a table's cell holds as one paragraph's tokens, as unitTokens joins whole lines. */
export function partTokens(parts: readonly LinePart[], own: Face, face: (s: TextSpan) => Face): InlineToken[] {
  let out: InlineToken[] = [];
  for (const p of parts) out = goingOn(out, lineTokens(p.line, p.from, own, face, p.to).out);
  return trimmed(out);
}

/**
 * Where each character of a line's text is drawn, its left and right, as its span sets it; null for a space the text
 * has between words that no span draws. The walk is lineTokens': spans in order, the text's spaces between them.
 */
export function charXs(line: TextLine): (readonly [number, number] | null)[] {
  const text = line.text;
  const out: (readonly [number, number] | null)[] = Array.from({ length: text.length }, () => null);
  let i = 0;
  for (const span of line.spans)
    for (let k = 0; k < span.text.length; k++) {
      const ch = span.text[k];
      while (i < text.length && text[i] !== ch && /\s/u.test(text[i] ?? "")) i++;
      if (text[i] !== ch) continue;
      out[i] = [span.xs[2 * k] ?? 0, span.xs[2 * k + 1] ?? 0];
      i++;
    }
  return out;
}

/** Tokens without the spaces at their two ends. */
function trimmed(tokens: readonly InlineToken[]): InlineToken[] {
  const out = [...tokens];
  const first = out[0];
  if (first?.t === "text") out[0] = { ...first, text: first.text.trimStart() };
  const last = out.at(-1);
  if (last?.t === "text") out[out.length - 1] = { ...last, text: last.text.trimEnd() };
  return out.filter((t) => t.t !== "text" || t.text !== "");
}
