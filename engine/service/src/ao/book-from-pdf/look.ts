// How a cell's words look and read: whether they are bold, the shade behind them, and their text, its lines joined as a
// page wraps them and a raised mark kept raised.
import type { InlineToken } from "@agentic-office/contracts";
import type { Drawn, PageModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { baselines, partsOf } from "../word-from-pdf/grid.ts";
import { partTokens } from "../word-from-pdf/text.ts";
import type { Face } from "../word-from-pdf/types.ts";
import { dayOf } from "./day.ts";
import { figureOf } from "./figure.ts";
import type { PrintedWord } from "./raw.ts";

export type FaceOf = (s: TextSpan) => Face;

/** Words are marked against a face that is neither bold nor slanted, so that a bold cell of a bold table says so. */
const PLAIN: Face = { font: "", size: 10, bold: false, italic: false, color: "000000" };

/** A cell's lines, top down over its pages, each the words on one baseline. */
function linesOf(words: readonly PrintedWord[]): PrintedWord[][] {
  return [...new Set(words.map((w) => w.page))]
    .sort((a, b) => a - b)
    .flatMap((page) => {
      const its = words.filter((w) => w.page === page);
      const order = baselines([...new Set(its.map((w) => w.line))]).map((r) => new Set<TextLine>(r.words.map((w) => w.line)));
      return order.map((of) => its.filter((w) => of.has(w.line)).sort((a, b) => a.x0 - b.x0));
    })
    .filter((l) => l.length > 0);
}

export const isBold = (words: readonly PrintedWord[], face: FaceOf): boolean =>
  words.length > 0 &&
  partTokens(partsOf(words), PLAIN, face).every((t) => t.t !== "text" || t.text.trim() === "" || t.marks.includes("b"));

const RAISED: Readonly<Record<string, string>> = Object.fromEntries(
  [..."0123456789+-()abcdefghijklmnoprstuvwxyz"].map((c, k) => [c, [..."⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁽⁾ᵃᵇᶜᵈᵉᶠᵍʰⁱʲᵏˡᵐⁿᵒᵖʳˢᵗᵘᵛʷˣʸᶻ"][k] ?? c]),
);
const LOWERED = new Map(Object.entries(RAISED).map(([c, r]) => [r, c]));
const ORDINAL = /^(?:st|nd|rd|th)$/u;
/** A mark after a figure that is no part of it: a raised one, a star or dagger, a letter or number in brackets. */
const NOTE = /\s?(?:[⁰¹²³⁴-⁹ᵃ-ᶻⁱⁿʰʲˡʳˢʷˣʸ]+(?:[,⁽⁾ ]+[⁰¹²³⁴-⁹ᵃ-ᶻⁱⁿʰʲˡʳˢʷˣʸ]+)*|[*†‡§¶#]+|\[(?:\d{1,2}|[a-z])\]|\([a-z]\))$/u;

const raisedOf = (t: InlineToken & { readonly t: "text" }): string =>
  t.marks.includes("sup") && !ORDINAL.test(t.text) ? [...t.text].map((c) => RAISED[c] ?? c).join("") : t.text;

const isFigure = (s: string): boolean => figureOf(s) !== null || dayOf(s) !== null;

/** Whether two lines are one figure or date its cell was too narrow for: "104." over "6". */
export const cutInTwo = (a: string, b: string): boolean =>
  /[\d/.,-]$/u.test(a) && /^[\d)]/u.test(b) && !isFigure(a) && (/\D$/u.test(a) || !isFigure(`${a} ${b}`)) && isFigure(`${a}${b}`);

/** Two lines of a cell as one text: no space after a hyphen, nor inside a figure or a date its cell was too narrow for. */
function joined(a: string, b: string): string {
  if (/[\p{L}\p{N}]-$/u.test(a)) return `${a}${b}`;
  if (a.endsWith("\u00ad")) return `${a.slice(0, -1)}${b}`;
  return cutInTwo(a, b) ? `${a}${b}` : `${a} ${b}`;
}

export interface CellText {
  /** Its words, a raised mark raised. */
  readonly text: string;
  /** The footnote's mark taken off a figure or a date; null for none. */
  readonly mark: string | null;
  /** Its last line is one small letter, which its cell may have been too narrow for: "Versio" over "n". */
  readonly cut: boolean;
}

/** A cell's words as text, the mark of a footnote after a figure apart from it. */
export function textOf(words: readonly PrintedWord[], face: FaceOf): CellText {
  const lines = linesOf(words).map((l) => partTokens(partsOf(l), PLAIN, face).map((t) => (t.t === "text" ? raisedOf(t) : "")).join(""));
  const cut = /^\p{Ll}$/u.test(lines.at(-1)?.trim() ?? "") && /\p{L}$/u.test(lines.at(-2) ?? "");
  const text = lines
    .reduce((a, b) => (a === "" ? b : joined(a, b)), "")
    .replace(/\s*(?:[.\u2026_]\s?){4,}$/u, "")
    .replace(/^([-+(\u2212\u2013])\s+(?=[\p{Sc}\d.,]+[)%]?$)/u, "$1")
    .trim();
  const noted = isFigure(text) ? null : NOTE.exec(text);
  const bare = noted === null ? "" : text.slice(0, noted.index);
  if (noted === null || !isFigure(bare)) return { text, mark: null, cut };
  return { text: bare, mark: [...noted[0].trim()].map((c) => LOWERED.get(c) ?? c).join(""), cut: false };
}

/** The shade behind a place of a page, "RRGGBB"; null for none or white. */
export function shadeAt(page: Pick<PageModel, "fills">, x: number, y: number): string | null {
  const area = (f: Drawn): number => (f.x1 - f.x0) * (f.bottom - f.top);
  const [best] = page.fills.filter((f) => f.x0 <= x && x <= f.x1 && f.top <= y && y <= f.bottom).sort((a, b) => area(a) - area(b));
  const hex = best?.color.replace(/^#/u, "").toUpperCase() ?? "FFFFFF";
  return hex === "FFFFFF" ? null : hex;
}
