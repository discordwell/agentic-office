// What a section's header or footer holds, line by line, as Word sets it: the strands (strands.ts) at one height are
// a line, each at the left, the middle or the right of the section's text, or at a tab stop of its own. A page's
// number is Word's field, and the count of pages after it too where it is the file's or the section's; the words round
// them are typed.
import type { Section } from "./sections.ts";
import type { HeadRule, PageNumber, Strand } from "./strands.ts";
import type { Face } from "./types.ts";

/** Typed words, or a field and what it shows. */
export type HeadText = { readonly text: string } | { readonly field: "PAGE" | "NUMPAGES" | "SECTIONPAGES"; readonly shown: string };

/** Where a piece of a line stands: at a side or the middle of the text, or at a tab stop, in points from its left. */
export type Place = "left" | "centre" | "right" | { readonly tab: "left" | "center" | "right"; readonly at: number };

export interface HeadPiece {
  readonly text: readonly HeadText[];
  readonly face: Face;
  readonly place: Place;
}

export interface HeadLine {
  readonly pieces: readonly HeadPiece[];
  /** The space over it, in points, where it stands further under the line before than Word's own. */
  readonly before: number;
  /** The rule under a header's last line, or over a footer's first. */
  readonly rule: HeadRule | null;
  /** How far right of the text its words reach, in points: 0 within it. */
  readonly past: number;
}

/** One header or footer: its lines from the top, and how far it stands from the page's edge, in points. */
export interface HeadStory {
  readonly lines: readonly HeadLine[];
  readonly off: number;
}

/** A page kind's header and footer; null for one with no words. */
export type Shown = Readonly<Record<Strand["side"], HeadStory | null>>;

/** One section's headers and footers. */
export interface SectionHeads {
  readonly default: Shown;
  /** Its first page's and its even pages' own; null where they show the default. */
  readonly first: Shown | null;
  readonly even: Shown | null;
  /** How wide its text is, in points. */
  readonly width: number;
  /** The number its first page has where the pages do not count on, and the letters its numbers are written in. */
  readonly start: number | null;
  readonly roman: "lower" | "upper" | null;
}

/** A line of type is this much higher than its size, and stands this much of it over its baseline (Word's own fonts). */
const [HIGH, OVER] = [1.15, 0.92];
/** Words set at an edge or the middle of the text stand there within this many points. */
const NEAR = 4;

/** The words of a strand, its page number and the count after it fields. `pages`: the PDF's, and the section's own. */
function wordsOf(s: Strand, pages: { readonly file: number; readonly section: readonly number[] }): HeadText[] {
  const n = s.number;
  if (n === null) return [{ text: s.text }];
  const all = [...s.pages.values()].sort((a, b) => a.page - b.page);
  const first = all.find((p) => pages.section.includes(p.page)) ?? all[0];
  const value = first?.text.slice(n.before.length, first.text.length - n.after.length) ?? "1";
  const whole = [{ text: n.before }, { field: "PAGE" as const, shown: value }];
  const total = totalOf(n, pages);
  const rest: HeadText[] = total === null || n.total === null ? [{ text: n.after }] : [{ text: n.total.between }, total, { text: n.total.after }];
  return [...whole, ...rest].filter((t) => !("text" in t) || t.text !== "");
}

/** The field that counts what a number is printed "of": the file's pages, the section's, or null where it is neither. */
export function totalOf(n: PageNumber, pages: { readonly file: number; readonly section: readonly number[] }): HeadText | null {
  if (n.total === null) return null;
  const shown = String(n.total.value);
  if (n.total.value === pages.file) return { field: "NUMPAGES", shown };
  return n.total.value === pages.section.length ? { field: "SECTIONPAGES", shown } : null;
}

/** A strand's words as the count finds them in the file: "#" for a field. */
export const shapeOf = (s: Strand, pages: { readonly file: number; readonly section: readonly number[] }): string =>
  wordsOf(s, pages).map((t) => ("text" in t ? t.text : "#")).join("");

/** Where a strand stands in a section's text, by the place it keeps on every page. */
function placeOf(s: Strand, left: number, right: number, width: number): Place {
  const [x0, mid, x1] = [s.x0 ?? NaN, s.mid ?? NaN, s.x1 ?? NaN];
  if (Math.abs(x0 - left) <= NEAR) return "left";
  if (Math.abs(x1 - right) <= NEAR) return "right";
  if (Math.abs(mid - (left + right) / 2) <= NEAR) return "centre";
  const round = (x: number): number => Math.round((x - left) * 2) / 2;
  if (Math.abs(mid - width / 2) <= NEAR / 2) return { tab: "center", at: round(width / 2) };
  if (s.x1 !== null && (s.x0 === null || (s.x0 + s.x1) / 2 > (left + right) / 2)) return { tab: "right", at: round(s.x1) };
  if (s.x0 !== null) return { tab: "left", at: round(s.x0) };
  return s.mid !== null ? { tab: "center", at: round(s.mid) } : { tab: "left", at: round(s.span[0]) };
}

/** The strands of one side as its lines, from the top of the page down. */
function storyOf(strands: readonly Strand[], side: Strand["side"], section: Section, file: number): HeadStory | null {
  const own = strands.filter((s) => s.side === side).sort((a, b) => (side === "head" ? a.off - b.off : b.off - a.off));
  const rows: Strand[][] = [];
  for (const s of own) {
    const row = rows.at(-1);
    if (row?.[0] !== undefined && Math.abs(row[0].off - s.off) <= 0.5 * s.face.size) row.push(s);
    else rows.push([s]);
  }
  const [top, end] = [rows[0]?.[0], rows.at(-1)?.[0]];
  if (top === undefined || end === undefined) return null;
  const { left, right } = section.setup.margins;
  // The line next to the page's text.
  const inner = side === "head" ? rows.length - 1 : 0;
  const lines = rows.map((row, k): HeadLine => {
    const [here, above] = [row[0], rows[k - 1]?.[0]];
    const step = above === undefined || here === undefined ? 0 : Math.abs(here.off - above.off) - HIGH * here.face.size;
    const pieces = [...row]
      .sort((a, b) => a.span[0] - b.span[0])
      .map((s) => ({ text: wordsOf(s, { file, section: section.pages }), face: s.face, place: placeOf(s, left, section.width - right, section.width) }));
    const past = Math.max(...row.map((s) => s.span[1])) - (section.width - right);
    return { pieces, before: step < 1 ? 0 : Math.round(step * 2) / 2, past: past <= NEAR ? 0 : Math.ceil(past), rule: k === inner ? (row.find((s) => s.rule !== null)?.rule ?? null) : null };
  });
  const off = side === "head" ? top.off - OVER * top.face.size : end.off - (HIGH - OVER) * end.face.size;
  return { lines, off: Math.max(0, Math.round(off * 2) / 2) };
}

/**
 * Every section's headers and footers, in order, one for each stretch of its text in columns or across: the first's
 * are the section's, and the rest go on with them and with its page numbers. `file`: how many pages the PDF has.
 */
export function headsOf(sections: readonly Section[], file: number): SectionHeads[] {
  let from = 0;
  return sections.flatMap((s) => {
    const { usual, first, even } = s.slots;
    const shown = (strands: readonly Strand[]): Shown => ({ head: storyOf(strands, "head", s, file), foot: storyOf(strands, "foot", s, file) });
    const count = [...usual, ...(even ?? []), ...(first ?? [])].find((x) => x.number !== null)?.number ?? null;
    const starts = count !== null && count.from !== from;
    from = count?.from ?? from;
    const own: SectionHeads = {
      default: shown(usual),
      first: first === null ? null : shown(first),
      even: even === null ? null : shown(even),
      width: s.width - s.setup.margins.left - s.setup.margins.right,
      start: starts ? (s.pages[0] ?? 1) + from : null,
      roman: count?.roman ?? null,
    };
    return s.flows.map((_, k) => (k === 0 ? own : { ...own, first: null, start: null }));
  });
}
