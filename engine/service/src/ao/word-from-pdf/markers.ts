// What may be a list item's marker in a PDF: a sign, a number or a letter its line starts with, one drawn apart on the
// line's baseline as Word's "o" in another font is, or a small shape beside the line, as a browser's round bullet is.
// Whether it is one, or a word of the line ("14. Mai", "A. Hobb"), items.ts reads from the lines round it.
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { charXs } from "./text.ts";
import type { NumberStyle } from "./types.ts";

/** A number as it stands in a marker: "(a)" is 1 in lower-case letters, and "i." is 1 in roman numerals or 9 in letters. */
export interface Value {
  readonly style: NumberStyle;
  readonly value: number;
}

export interface Marker {
  /** As the PDF prints it; "" for a shape. */
  readonly text: string;
  /** The sign Word writes for a bullet, or the signs round a number and what it may be. */
  readonly mark:
    | { readonly k: "bullet"; readonly sign: string }
    | { readonly k: "number"; readonly before: string; readonly after: string; readonly values: readonly Value[] };
  /** Where it is drawn, and where the words after it start. */
  readonly x0: number;
  readonly x1: number;
  readonly at: number;
  /** How many characters of its line's text it takes. */
  readonly cut: number;
  /** A sign no line of words starts with; a dash, a star or a number may be a word. */
  readonly sure: boolean;
}

/** A line's marker that is no part of its text: a line of its own on its baseline, or a shape. */
export type Apart = Pick<Marker, "text" | "mark" | "x0" | "x1">;

/** Signs only a list starts a line with, and a sign font's own bullets by its private codes. */
const SURE = /^[•◦▪▫‣⁃●○■□►▸➢➤✓✔❖\uF000-\uF0FF]$/u;
const DASH = /^[·∙\-–—*]$/u;
/** Word's second and third bullets in fonts of their own: a letter unless drawn apart or in another font. */
const APART = /^[o§]$/u;
/** The "o" of a list typed in the text's own font: a letter unless the lines round it are a list's (items.ts). */
export const LETTER = "o";
const NUMBER = /^(\(?)(\d{1,3}|[ivxlc]{1,6}|[IVXLC]{1,6}|[a-zA-Z])([.)])$/u;
/** Sign fonts' codes by the sign each draws (Symbol, Wingdings). */
const SIGNS: Readonly<Record<string, string>> = {
  "\uf0b7": "•",
  "\uf0a7": "▪",
  "\uf0d8": "➢",
  "\uf0fc": "✓",
  "\uf076": "❖",
  "\uf0a8": "□",
  "\uf06f": "□",
  "§": "▪",
  "●": "•",
  "·": "•",
  "∙": "•",
  "‣": "•",
};

const ROMAN: Readonly<Record<string, number>> = { i: 1, v: 5, x: 10, l: 50, c: 100 };

/** What a marker's number, letter or roman numeral may be. */
function valuesOf(text: string): Value[] {
  if (/^\d/u.test(text)) return Number(text) === 0 ? [] : [{ style: "decimal", value: Number(text) }];
  const upper = text === text.toUpperCase();
  const low = text.toLowerCase();
  const each = [...low].map((c) => ROMAN[c] ?? Number.NaN);
  const roman = each.reduce((n, v, k) => n + (v < (each[k + 1] ?? 0) ? -v : v), 0);
  const isRoman = /^c?(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})$/u.test(low) && roman > 0;
  return [
    ...(isRoman ? [{ style: upper ? ("upperRoman" as const) : ("lowerRoman" as const), value: roman }] : []),
    ...(low.length === 1 ? [{ style: upper ? ("upperLetter" as const) : ("lowerLetter" as const), value: low.charCodeAt(0) - 96 }] : []),
  ];
}

/** A marker's words as a marker, or null: "•", "–", "3.", "(b)", "o"; "§" only where it is drawn `apart` from its line. */
function markOf(text: string, apart: boolean): { mark: Marker["mark"]; sure: boolean } | null {
  if (SURE.test(text) || (apart && APART.test(text)))
    return { mark: { k: "bullet", sign: SIGNS[text] ?? (text >= "\uf000" && text <= "\uf0ff" ? "•" : text) }, sure: true };
  if (DASH.test(text) || text === LETTER) return { mark: { k: "bullet", sign: SIGNS[text] ?? text }, sure: false };
  const m = NUMBER.exec(text);
  const values = m === null ? [] : valuesOf(m[2] ?? "");
  if (m === null || values.length === 0 || (m[1] === "(" && m[3] === ".")) return null;
  return { mark: { k: "number", before: m[1] ?? "", after: m[3] ?? "", values }, sure: false };
}

/** The markers drawn apart, each by the line of words right of it: lines that are only a marker, and small shapes. */
export function apartOf(page: PageModel, lines: readonly TextLine[]): { of: Map<TextLine, Apart>; used: Set<TextLine> } {
  const of = new Map<TextLine, Apart>();
  const used = new Set<TextLine>();
  const marks = new Map(lines.flatMap((l) => {
    const m = l.dir === 0 ? markOf(l.text.trim(), true) : null;
    return m === null ? [] : [[l, m.mark] as const];
  }));
  const right = (x1: number, near: (l: TextLine) => boolean, reach: number): TextLine | null =>
    lines
      .filter((l) => l.dir === 0 && !marks.has(l) && !of.has(l) && near(l) && l.rect.x0 - x1 > -1 && l.rect.x0 - x1 <= reach)
      .sort((a, b) => a.rect.x0 - b.rect.x0)[0] ?? null;
  for (const [m, mark] of marks) {
    const size = m.spans[0]?.size ?? 10;
    const line = right(m.rect.x1, (l) => Math.abs(l.base - m.base) <= 0.4 * size, 6 * size);
    if (line === null) continue;
    of.set(line, { text: m.text.trim(), mark, x0: m.rect.x0, x1: m.rect.x1 });
    used.add(m);
  }
  for (const s of shapesOf(page)) {
    const size = (l: TextLine): number => l.spans[0]?.size ?? 10;
    const middle = (s.top + s.bottom) / 2;
    const beside = (l: TextLine): boolean =>
      middle < l.base && middle > l.base - 0.75 * size(l) && s.x1 - s.x0 <= 0.7 * size(l) && s.x1 - s.x0 >= 0.12 * size(l);
    const line = right(s.x1, beside, 22);
    if (line !== null) of.set(line, { text: "", mark: { k: "bullet", sign: s.open ? "◦" : "•" }, x0: s.x0, x1: s.x1 });
  }
  return { of, used };
}

interface Shape {
  readonly x0: number;
  readonly x1: number;
  readonly top: number;
  readonly bottom: number;
  /** Drawn as an outline. */
  readonly open: boolean;
}

/** A page's small shapes, about as wide as they are high: its fills, and its strokes that touch each other. */
function shapesOf(page: PageModel): Shape[] {
  const small = (s: Shape): boolean => {
    const [w, h] = [s.x1 - s.x0, s.bottom - s.top];
    return w <= 9 && h <= 9 && w >= 1 && h >= 1 && w / h <= 1.5 && h / w <= 1.5;
  };
  const outlines: Shape[] = [];
  for (const s of page.strokes) {
    if (s.x1 - s.x0 > 9 || s.bottom - s.top > 9) continue;
    const k = outlines.findIndex((o) => s.x0 <= o.x1 + 1 && s.x1 >= o.x0 - 1 && s.top <= o.bottom + 1 && s.bottom >= o.top - 1);
    const o = outlines[k];
    if (o === undefined) outlines.push({ ...s, open: true });
    else
      outlines[k] = {
        x0: Math.min(o.x0, s.x0),
        x1: Math.max(o.x1, s.x1),
        top: Math.min(o.top, s.top),
        bottom: Math.max(o.bottom, s.bottom),
        open: true,
      };
  }
  return [...page.fills.map((f) => ({ ...f, open: false })), ...outlines].filter(small);
}

/** The marker a line starts with, in its text or drawn apart; null for none. */
export function markerOf(line: TextLine, apart: Apart | undefined): Marker | null {
  if (apart !== undefined) return { ...apart, at: line.rect.x0, cut: 0, sure: true };
  const text = line.text;
  const lead = text.length - text.trimStart().length;
  const word = /^\S+(?=\s)/u.exec(text.slice(lead))?.[0] ?? "";
  const [first, second] = line.spans;
  const own = first !== undefined && second !== undefined && first.text.trim() === word && first.font !== second.font;
  const m = word === "" ? null : markOf(word, own);
  if (m === null) return null;
  const cut = lead + word.length + (/^\s*/u.exec(text.slice(lead + word.length))?.[0].length ?? 0);
  const xs = charXs(line);
  return { text: word, ...m, x0: line.rect.x0, x1: xs[lead + word.length - 1]?.[1] ?? line.rect.x0, at: xs[cut]?.[0] ?? line.rect.x0, cut };
}
