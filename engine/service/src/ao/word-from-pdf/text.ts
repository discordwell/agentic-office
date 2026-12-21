// A unit's words as inline tokens, and the faces its spans are drawn in. A paragraph's lines join with one space; a
// line that ends in a hyphen before a word in lower case joins it with no space, the hyphen kept (a hard one is the
// word's own: "north-east"), and one the PDF draws as a soft hyphen is taken off. Words set bold or italic against
// their unit's own face keep that mark.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import type { PdfModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import type { Face } from "./types.ts";

const ITALIC = /italic|oblique/iu;
const SOFT_HYPHEN = "\u00ad";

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

/** Each span's face, its font named by family. */
export function faceReader(model: PdfModel): (s: TextSpan) => Face {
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

/** Text tokens with marks, a run of one marking kept as one token. */
class Tokens {
  readonly out: InlineToken[] = [];
  push(text: string, marks: readonly Mark[]): void {
    const last = this.out.at(-1);
    if (last?.t === "text" && last.marks.join() === marks.join())
      this.out[this.out.length - 1] = { ...last, text: last.text + text };
    else this.out.push({ t: "text", text, marks });
  }
}

/**
 * A line's words from character `cut`, each span's against `own`: bold or italic where the unit's own face is not. The
 * line's text spaces its words; the spans hold its characters in the same order. The characters a box drawn over them
 * hides are left out, as no reader of the page sees them.
 */
function lineTokens(line: TextLine, cut: number, own: Face, face: (s: TextSpan) => Face): Tokens {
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
    if (k < cut) return false;
    if (hidden(k)) gap = true;
    else if (/\s/u.test(text[k] ?? "")) return !spaced();
    else if (gap && !spaced()) t.push(" ", []);
    if (!hidden(k)) gap = false;
    return !hidden(k);
  };
  let i = 0;
  for (const span of line.spans) {
    const f = face(span);
    const marks: Mark[] = [
      ...(f.bold && !own.bold ? (["b"] as const) : []),
      ...(f.italic && !own.italic ? (["i"] as const) : []),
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

/** Tokens `b` after `a` as one paragraph's words: a space between, or none after a hyphen that breaks a word. */
export function joined(a: readonly InlineToken[], b: readonly InlineToken[]): InlineToken[] {
  const head = trimmed(a);
  const tail = trimmed(b);
  const end = plainText(head);
  const next = plainText(tail);
  if (end === "") return tail;
  if (next === "") return head;
  const out = new Tokens();
  for (const t of head) if (t.t === "text") out.push(t.text, t.marks);
  const last = out.out.at(-1);
  const lower = /^\p{Ll}/u.test(next);
  if (last?.t === "text" && last.text.endsWith(SOFT_HYPHEN) && lower)
    out.out[out.out.length - 1] = { ...last, text: last.text.slice(0, -1) };
  else if (!(/\p{L}-$/u.test(end) && lower)) out.push(" ", []);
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

/** Tokens without the spaces at their two ends. */
function trimmed(tokens: readonly InlineToken[]): InlineToken[] {
  const out = [...tokens];
  const first = out[0];
  if (first?.t === "text") out[0] = { ...first, text: first.text.trimStart() };
  const last = out.at(-1);
  if (last?.t === "text") out[out.length - 1] = { ...last, text: last.text.trimEnd() };
  return out.filter((t) => t.t !== "text" || t.text !== "");
}
