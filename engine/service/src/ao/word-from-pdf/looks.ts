// A PDF's page set-up and fonts in a Word file's terms. The paper is the first text page's, named where it is one of
// the folder's papers; the margins are where its body text stands, the head and foot of each page left out. A font
// Word has keeps its name; a clone of one (Carlito for Calibri) takes the name whose widths it has; any other takes the
// nearest of its class, said as a font replaced.
import { classOf } from "../../core/fit/classes.ts";
import table from "../../core/fit/metrics.generated.json" with { type: "json" };
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { PAPERS } from "../../folder/docx/render/sections.ts";
import type { Unit } from "./read.ts";
import type { Face, FontSwap, Margins, PageSetup } from "./types.ts";

/** A clone's family by the name of the face whose widths it has, and the faces of the table by their own name. */
const CLONES = new Map(table.faces.map((f) => [f.family.toLowerCase(), f.microsoft]));
/** Fonts a Word installation has, beside the table's: a PDF that names one keeps it. */
const WORD_HAS = new Set([
  ...table.faces.map((f) => f.microsoft.toLowerCase()),
  ...["aptos", "book antiqua", "bookman old style", "calibri light", "candara", "century gothic", "comic sans ms"],
  ...["consolas", "constantia", "corbel", "garamond", "lucida console", "palatino linotype", "segoe ui", "tahoma"],
  ...["trebuchet ms", "verdana"],
]);
/** Each class's Word font, the one whose widths its free clone (liberation sans, serif or mono) has. */
const BY_CLASS = {
  sans: CLONES.get("liberation sans") ?? "Arial",
  serif: CLONES.get("liberation serif") ?? "Arial",
  mono: CLONES.get("liberation mono") ?? "Arial",
} as const;
/** PostScript's base fonts by the Word font of their widths. */
const BASE14: ReadonlyMap<string, string> = new Map([
  ["helvetica", BY_CLASS.sans],
  ["times", BY_CLASS.serif],
  ["courier", BY_CLASS.mono],
]);

/** The font a Word file names for a PDF's family, and whether it is a swap. */
export function wordFont(family: string): FontSwap {
  const low = family.toLowerCase();
  if (WORD_HAS.has(low) || low === "") return { from: family, to: family, sameWidths: true };
  const clone = CLONES.get(low) ?? BASE14.get(low);
  if (clone !== undefined) return { from: family, to: clone, sameWidths: true };
  return { from: family, to: BY_CLASS[classOf(family, null)], sameWidths: false };
}

/** A length rounded as a person sets it: to a millimetre on a metric paper, else to an eighth of an inch, near one. */
function rounded(pt: number, metric: boolean): number {
  const step = metric ? 72 / 25.4 : 9;
  const near = Math.round(pt / step) * step;
  return Math.abs(near - pt) <= 1.5 ? Math.round(near * 10) / 10 : Math.round(pt * 2) / 2;
}

/**
 * A margin the text stands back from at least `gap`: the margin opposite, `other`, where the text does not reach past
 * it (pages are mostly set alike on both sides), unless the text proves its own edge (`proved`), else `gap`.
 */
const sideOf = (gap: number, other: number, slack: number, proved: boolean): number =>
  gap < other - slack || (proved && gap > other + slack) ? gap : other;

/**
 * Two opposite margins, rounded; where they would leave less than two inches between them (a page whose few words sit
 * at one edge), at most an inch each, so the Word file's page has room for its text.
 */
function roomy<A extends string, B extends string>(
  a: number,
  b: number,
  across: number,
  an: A,
  bn: B,
  metric: boolean,
): Record<A | B, number> {
  const room = across - a - b >= 144;
  return {
    [an]: rounded(room ? a : Math.min(a, 72), metric),
    [bn]: rounded(room ? b : Math.min(b, 72), metric),
  } as Record<A | B, number>;
}

/** Whether three lines or more end within a point of the rightmost, as justified or full lines do at the margin. */
function flushRight(lines: readonly TextLine[]): boolean {
  const x1 = Math.max(...lines.map((l) => l.rect.x1));
  return lines.filter((l) => x1 - l.rect.x1 <= 1).length >= 3;
}

/**
 * The page set-up of the first page with body text, and its margins from where the body's lines stand. The bottom is
 * read on pages the body goes on from (a last page ends where its words do) and is the top's where none is.
 */
export function setupOf(model: PdfModel, units: readonly Unit[]): PageSetup {
  const n = units[0]?.page ?? 1;
  const page = model.pages[n - 1] ?? model.pages[0];
  const { w, h } = page === undefined ? { w: 612, h: 792 } : displaySize(page);
  const [short, long] = [Math.min(w, h), Math.max(w, h)];
  const named = PAPERS.find(([, s, l]) => Math.abs(s / 20 - short) <= 1 && Math.abs(l / 20 - long) <= 1);
  const metric = named !== undefined && named[0].startsWith("A");
  const paper = named?.[0] ?? `${Math.round(short * 10) / 10} × ${Math.round(long * 10) / 10} pt`;
  const same = units.filter((u) => model.pages[u.page - 1]?.size === page?.size);
  const all = same.flatMap((u) => u.lines);
  if (all.length === 0)
    return { paper, landscape: w > h, metric, margins: { top: 72, right: 72, bottom: 72, left: 72 } };
  const size = (u: Unit): number => u.lines[0]?.spans[0]?.size ?? 10;
  const last = Math.max(...same.map((u) => u.page));
  const top = Math.max(0, Math.min(...same.map((u) => Math.min(...u.lines.map((l) => l.rect.top)) - 0.25 * size(u))));
  const ends = same
    .filter((u) => u.page < last)
    .map((u) => h - Math.max(...u.lines.map((l) => l.rect.bottom)) - 0.25 * size(u));
  const line = 1.5 * Math.max(...same.map(size));
  // No glyph stands in the bottom margin: the gap under the lowest is as much as the margin can be.
  const low = Math.max(0, h - Math.max(...all.map((l) => l.rect.bottom)));
  const left = Math.min(...all.map((l) => l.rect.x0));
  const right = sideOf(w - Math.max(...all.map((l) => l.rect.x1)), left, 6, flushRight(all));
  // A page the text goes on from ends at its margin, unless every such page ends early (a packet of short pages):
  // a bottom that would leave less than half the page to text is not read so.
  const end = Math.max(0, Math.min(...ends));
  const read = ends.length > 0 && h - top - end >= h / 2;
  const bottom = Math.min(low, read ? sideOf(end, top, line, true) : top);
  const margins: Margins = {
    ...roomy(top, bottom, h, "top", "bottom", metric),
    ...roomy(left, right, w, "left", "right", metric),
  };
  return { paper, landscape: w > h, metric, margins };
}

/** A face with its font as the Word file names it. */
export const inWord = (f: Face): Face => ({ ...f, font: wordFont(f.font).to });

/** The fonts the faces name that the Word file names otherwise, each once. */
export function swapsOf(faces: readonly (Face | null)[]): FontSwap[] {
  const out = new Map<string, FontSwap>();
  for (const f of faces) {
    if (f === null) continue;
    const s = wordFont(f.font);
    if (s.to !== s.from) out.set(s.from, s);
  }
  return [...out.values()];
}
