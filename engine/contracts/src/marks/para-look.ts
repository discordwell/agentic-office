// A paragraph's own indent and tab stops as look words: "indent 36 pt", "right indent 18 pt", "first line 18 pt",
// "hanging 18 pt" and "tabs 36 pt, 432 pt right dotted", in a line's [ ] or a cell paragraph's, so an agent need not
// read them from the file's XML.
import type { ParaIndent, TabStop } from "@agentic-office/types";
import { POINTS_IN } from "./length.ts";
import { numberSize } from "./number-look.ts";
import { HEIGHT_FORMS, heightOf } from "./row-height.ts";

/** What look words say of a paragraph's own indent and tab stops; a field absent was not said. */
export interface ParaLook {
  indent?: { left?: number; right?: number; first?: number };
  tabs?: TabStop[];
}

const NUMBER = "(-?\\d+(?:\\.\\d+)?)";
const INDENT = new RegExp(`^(indent|right indent|first line|hanging) ${NUMBER} pt$`, "u");
/** A line spacing as a save reads it, a number of lines. */
const LINES = /^line -?\d+(?:\.\d+)?$/u;
const ALIGNS = ["center", "right", "decimal", "bar"] as const;
const LEADERS: Readonly<Record<string, NonNullable<TabStop["leader"]>>> = {
  dotted: "dot",
  dashed: "hyphen",
  underlined: "underscore",
  heavy: "heavy",
  "middle dots": "middleDot",
};
const LEADER_WORDS = Object.fromEntries(Object.entries(LEADERS).map(([w, l]) => [l, w]));
const TAB = new RegExp(
  `^${NUMBER} pt(?: (center|right|decimal|bar))?(?: (${Object.keys(LEADERS).join("|")}))?$`,
  "u",
);

/** A number with no unit, as "72" in "tabs 72, 144 pt": it takes the unit the list's last item says. */
const BARE = new RegExp(`^${NUMBER}$`, "u");
/** The list's last item says its unit, as `form` reads it. */
const unitLast = (items: readonly string[], form: RegExp): boolean => form.test(items.at(-1) ?? "");

function tabOf(text: string): TabStop | null {
  const m = TAB.exec(text.trim());
  if (m === null) return null;
  const align = ALIGNS.find((a) => a === m[2]);
  const leader = m[3] === undefined ? undefined : LEADERS[m[3]];
  return {
    pos: Number(m[1]),
    ...(align === undefined ? {} : { align }),
    ...(leader === undefined ? {} : { leader }),
  };
}

/** One look word read into `out`; false when it says no indent or tab stops. */
export function paraLookWord(word: string, out: ParaLook): boolean {
  const ind = INDENT.exec(word);
  if (ind !== null) {
    const v = Number(ind[2]);
    const indent = { ...out.indent };
    if (ind[1] === "indent") indent.left = v;
    else if (ind[1] === "right indent") indent.right = v;
    else indent.first = ind[1] === "hanging" ? -v : v;
    out.indent = indent;
    return true;
  }
  if (!word.startsWith("tabs ")) return false;
  const stops = word.slice(5).split(",").map((x) => x.trim());
  const tabs = stops.map((x) => tabOf(BARE.test(x) && unitLast(stops, TAB) ? `${x} pt` : x));
  if (tabs.some((t) => t === null)) return false;
  out.tabs = tabs.filter((t): t is TabStop => t !== null);
  return true;
}

/** A height as a guess writes one: "height at least 24 pt", "row height 8 mm". */
const HEIGHT_LIKE =
  /^(?:(?:rows|height) (?:at least )?-?[\d.,]|(?:row|heights|row heights?) (?:at least )?[\d.,]+ ?(?:pt|mm|cm|in)$)/u;

/**
 * A paragraph's line spacing or a table's rows' height in no form a save reads, as "line exactly 14 pt" or "rows 2000
 * pt": read as a font of that name, it would set the words' size. So is "height 24 pt" in any [ ] but the one before a
 * row's first "|", which is read before this asks (parse/table-words.ts rowLead).
 */
export const unreadHeightWord = (word: string): boolean =>
  (/^(?:line (?:(?:spacing|height|exactly|at least) )?|leading |exactly |at least )-?[\d.,]/u.test(word) && !LINES.test(word)) ||
  (HEIGHT_LIKE.test(word) && heightOf(word, "rows") === null);

/** How the line spacing or the height such a word means is written. */
export const heightForm = (word: string): string =>
  /^(?:line|leading|exactly|at least) /u.test(word)
    ? "a paragraph's line spacing as line 1.15, in lines from 0.06 to 132, and not as a height in points"
    : `the height of a table's rows as [rows 143.5 mm] or [rows at least 20 mm] on its ⟦table⟧ line, or a row's ${HEIGHT_FORMS} before its first |, each at most 1584 pt`;

/** A word of a paragraph's own look beside its face: its indent, its tab stops, or the size of its number. */
export const isParaLookWord = (word: string): boolean =>
  paraLookWord(word, {}) || numberSize(word) !== null;

/**
 * A word that starts as an indent or tab stops do and reads as neither. Read as nothing, a guessed word would take a
 * line's tab stops off.
 */
export const unreadParaWord = (word: string): boolean =>
  /^(?:tabs|indent|right indent|first line|hanging) /u.test(word) && !isParaLookWord(word);

/** How an indent and tab stops are written, from the words the reader takes. */
export const PARA_LOOK_FORMS: string = `tab stops as tabs 36 pt, 432 pt right dotted: each stop's points, then ${ALIGNS.join(", ")} or nothing for left, then ${Object.keys(LEADERS).join(", ")} or nothing; an indent as indent 36 pt, right indent 18 pt, first line 18 pt or hanging 18 pt`;

/** Points as the folder writes them: at most two decimals. */
const pt = (v: number): string => `${Math.round(v * 100) / 100} pt`;

/** A paragraph's own indent and tab stops as look words, in a fixed order; none for none. */
export function paraLookWords(indent: ParaIndent | null, tabs: readonly TabStop[]): string[] {
  const out: string[] = [];
  if (indent?.left !== undefined && indent.left !== 0) out.push(`indent ${pt(indent.left)}`);
  if (indent?.right !== undefined && indent.right !== 0)
    out.push(`right indent ${pt(indent.right)}`);
  if (indent?.first !== undefined && indent.first !== 0)
    out.push(indent.first < 0 ? `hanging ${pt(-indent.first)}` : `first line ${pt(indent.first)}`);
  if (tabs.length > 0) {
    const said = tabs.map((t) =>
      [pt(t.pos), t.align, t.leader === undefined ? undefined : LEADER_WORDS[t.leader]]
        .filter((w) => w !== undefined)
        .join(" "),
    );
    out.push(`tabs ${said.join(", ")}`);
  }
  return out;
}

const WIDTH = /^(\d+(?:\.\d+)?) ?(pt|mm|cm|in)$/u;

/** A width in points; one in another unit to the twentieth of a point the file holds. */
const widthIn = (n: number, unit: string): number =>
  unit === "pt" ? n : Math.round(n * (POINTS_IN[unit] ?? 1) * 20) / 20;

/**
 * A table line's "widths 120 pt, 216 pt" as points, its grid columns left to right, in pt, mm, cm or in, a width with
 * no unit taking the last's, as "widths 5, 3 cm"; null for any other word.
 */
export function widthsOf(word: string): number[] | null {
  if (!word.startsWith("widths ")) return null;
  const items = word.slice(7).split(",").map((x) => x.trim());
  const last = WIDTH.exec(items.at(-1) ?? "")?.[2];
  const all = items.map((x) =>
    WIDTH.exec(BARE.test(x) && last !== undefined ? `${x} ${last}` : x),
  );
  return all.every((m) => m !== null)
    ? all.map((m) => widthIn(Number(m?.[1]), m?.[2] ?? "pt"))
    : null;
}

/** A table line's "width 450 pt" or "width 100%": its whole width, as set_table's width; null for any other word. */
export function tableWidthOf(word: string): { points: number } | { percent: number } | null {
  const m = /^width (\d+(?:\.\d+)?)( pt|%)$/u.exec(word);
  if (m === null) return null;
  return m[2] === "%" ? { percent: Number(m[1]) } : { points: Number(m[1]) };
}

/** A table's whole width as its line's word. */
export const tableWidthWord = (w: { points: number } | { percent: number }): string =>
  "points" in w ? `width ${pt(w.points)}` : `width ${Math.round(w.percent * 10) / 10}%`;

/** A table's grid column widths in points as its line's word. */
export const widthsWord = (points: readonly number[]): string =>
  `widths ${points.map(pt).join(", ")}`;

/** A look word as the folder shows it: "tabs 72, 144 pt" and "widths 150, 110 pt" with each one's unit. */
export function shownWord(word: string): string {
  const widths = widthsOf(word);
  if (widths !== null) return widthsWord(widths);
  const look: ParaLook = {};
  if (!word.startsWith("tabs ") || !paraLookWord(word, look)) return word;
  return paraLookWords(null, look.tabs ?? [])[0] ?? word;
}

/** A table line's "gutter 24 pt": the room between its columns' words, as set_table's gutter; null for any other word. */
export function gutterOf(word: string): number | null {
  const m = /^gutter (\d+(?:\.\d+)?) pt$/u.exec(word);
  return m === null ? null : Number(m[1]);
}

/** The room between a table's columns' words as its line's word. */
export const gutterWord = (points: number): string => `gutter ${pt(points)}`;
