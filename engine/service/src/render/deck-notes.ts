// A deck's layout notes, each one line and a fact with numbers measured on the drawn slides: text drawn past its box,
// set beside what core/fit measured; two pieces' text drawn over each other; a slide whose lower part holds nothing of
// its own; text off the slide. A note names only a fault the drawn page shows, so a box measured to overflow and drawn
// whole says nothing. Each rule says nothing where its fact is in doubt, and nothing of a slide's footers.
import type { LayoutNote } from "@agentic-office/contracts/render";
import type { Rect } from "@agentic-office/types";
import type { DeckPiece, DeckSlide } from "./deck-types.ts";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import type { Placement } from "./place.ts";
import { length } from "./word-measure.ts";

export interface SlideRead {
  readonly page: DrawnPage;
  readonly slide: DeckSlide | null;
  /** The slide's lines, less what repeats on every slide's edge (a slide number, a footer). */
  readonly lines: readonly DrawnLine[];
  readonly placed: Placement;
}

/** Text drawn this far past its box, in points (about 1 mm), is past it: an inset or a descender is less. */
const BOX_SLACK = 2.8;
/** Two lines that cover each other by less than this in both directions do not overlap. */
const OVERLAP_SLACK = 2;
/** A slide whose lower part holds nothing of its own for at least this share of its height is noted. */
const LOWER_EMPTY = 0.45;
/** An object at least this share of the slide's width and height is its background. */
const BACKGROUND = 0.9;

function union(rects: readonly Rect[]): Rect {
  return {
    x0: Math.min(...rects.map((r) => r.x0)),
    top: Math.min(...rects.map((r) => r.top)),
    x1: Math.max(...rects.map((r) => r.x1)),
    bottom: Math.max(...rects.map((r) => r.bottom)),
  };
}

/** How far a drawn text runs past a box on all its sides together, in points; 0 inside it. */
const outside = (d: DeckPiece["box"], b: DeckPiece["box"]): number =>
  Math.max(0, b.x0 - d.x0) +
  Math.max(0, d.x1 - b.x1) +
  Math.max(0, b.top - d.top) +
  Math.max(0, d.bottom - b.bottom);

/**
 * The lines a piece's text was found in, each only as far as its own words: a line may hold another piece's too.
 * Words the slide draws in more than one place (a key's "Done" a table's cell also holds) are taken where they are
 * drawn nearest the piece's box, not at the first place the drawing holds them. A box wholly off the page draws none
 * of its words: those found are another piece's. Of boxes side by side a drawing may give one's last line first, and
 * the text found then goes on in the next box: a line that starts and ends beside the box is not its own, nor is the
 * last of a text found in part where it stops inside a line.
 */
function drawnText(r: SlideRead, p: DeckPiece): { lines: readonly Rect[] } | null {
  const at = r.placed.located.get(p.anchor);
  const { box } = p;
  const off = box.x1 <= 0 || box.bottom <= 0 || box.x0 >= r.page.w || box.top >= r.page.h;
  if (at === undefined || off) return null;
  const { stream } = r.placed;
  const key = stream.slice(at.from, at.to);
  const spots = [at.from];
  if (at.whole)
    for (let k = stream.indexOf(key); k >= 0; k = stream.indexOf(key, k + 1))
      if (k !== at.from) spots.push(k);
  const last = r.placed.linesIn(at.from, at.to).at(-1);
  const broken = !at.whole && last !== undefined && last.from > at.from && last.to > at.to;
  const to = broken ? last.from - at.from : key.length;
  const beside = (l: DeckPiece["box"]): boolean => l.x0 >= box.x1 || l.x1 <= box.x0;
  const found = spots
    .map((k) => r.placed.partsIn(k, k + to).filter((l) => !beside(l)))
    .filter((lines) => lines.length > 0);
  const near = (lines: readonly DeckPiece["box"][]): number => outside(union(lines), p.box);
  const lines = found.reduce((a, b) => (near(b) < near(a) ? b : a), found[0] ?? []);
  return { lines };
}

/** How far the text runs past each side of its box; a growing box has no bottom to run past. */
function past(drawn: Rect, p: DeckPiece): { side: string; by: number } | null {
  const sides = [
    { side: "below", by: p.grows ? 0 : drawn.bottom - p.box.bottom },
    { side: "above", by: p.box.top - drawn.top },
    { side: "right of", by: drawn.x1 - p.box.x1 },
    { side: "left of", by: p.box.x0 - drawn.x0 },
  ].sort((a, b) => b.by - a.by);
  const far = sides[0];
  return far !== undefined && far.by > BOX_SLACK ? far : null;
}

/** Letters of a piece's words that name it: who looks at a deck that no folder stands beside knows no anchor. */
const NAMED = 40;
function named({ anchor, text }: DeckPiece): string {
  const words = text.replace(/\s+/gu, " ").trim();
  return `${words === "" ? "" : `"${words.length > NAMED ? `${words.slice(0, NAMED - 1).trimEnd()}…` : words}" `}{${anchor}}`;
}

/** The pieces whose drawn place is the deck's: a footer's is the converter's. */
const measured = (r: SlideRead): readonly DeckPiece[] =>
  (r.slide?.pieces ?? []).filter((p) => !p.footer);

function boxNotes(r: SlideRead, n: number): LayoutNote[] {
  const out: LayoutNote[] = [];
  for (const p of measured(r)) {
    const d = drawnText(r, p);
    if (d === null || d.lines.length === 0) continue;
    const off = past(union(d.lines), p);
    if (off === null) continue;
    const says = p.fit === "fits" ? "; the measurement said it fits, so the two disagree" : "";
    out.push({
      kind: "text_outside_box",
      page: n,
      text: `slide ${n}: the text of ${named(p)} runs ${length(off.by)} ${off.side} its box as drawn${says}; a larger box takes it whole`,
    });
  }
  return out;
}

const covers = (a: Rect, b: Rect): boolean =>
  Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > OVERLAP_SLACK &&
  Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > OVERLAP_SLACK;

function overlapNotes(r: SlideRead, n: number): LayoutNote[] {
  if (r.slide?.clicks === true) return [];
  const drawn = measured(r).flatMap((p) => {
    const d = drawnText(r, p);
    return d === null ? [] : [{ p, lines: d.lines }];
  });
  const out: LayoutNote[] = [];
  drawn.forEach((a, i) => {
    for (const b of drawn.slice(i + 1)) {
      if (!a.lines.some((x) => b.lines.some((y) => covers(x, y)))) continue;
      out.push({
        kind: "text_overlap",
        page: n,
        text: `slide ${n}: the text of ${named(a.p)} and of ${named(b.p)} are drawn over each other; one of them moved clear, or its box made larger, parts them`,
      });
    }
  });
  return out;
}

/** The lowest point of what the slide itself draws: its lines, and its objects but backgrounds and what every
 * slide repeats at one place. null when it draws nothing of its own. */
function ownBottom(r: SlideRead, repeated: ReadonlySet<string>): number | null {
  const p = r.page;
  const footers = new Set(
    (r.slide?.pieces ?? []).flatMap((x) => {
      const at = x.footer ? r.placed.located.get(x.anchor) : undefined;
      return at === undefined ? [] : r.placed.linesIn(at.from, at.to).map((l) => l.line);
    }),
  );
  const lines = r.lines.filter((l) => !footers.has(l));
  const own = p.objects.filter(
    (o) =>
      o.kind !== "text" &&
      !repeated.has(rectKey(o.rect)) &&
      !(
        o.rect.x1 - o.rect.x0 >= p.w * BACKGROUND && o.rect.bottom - o.rect.top >= p.h * BACKGROUND
      ),
  );
  const bottoms = [
    ...lines.map((l) => l.rect.bottom),
    ...own.map((o) => Math.min(o.rect.bottom, p.h)),
  ];
  return bottoms.length === 0 ? null : Math.max(...bottoms);
}

const rectKey = (r: Rect): string =>
  [r.x0, r.top, r.x1, r.bottom].map((v) => Math.round(v)).join(",");

/** Objects drawn at one place on more than two slides: the master's and the layout's. */
function repeatedObjects(reads: readonly SlideRead[]): Set<string> {
  const seen = new Map<string, number>();
  for (const r of reads)
    for (const k of new Set(r.page.objects.map((o) => rectKey(o.rect))))
      seen.set(k, (seen.get(k) ?? 0) + 1);
  return new Set([...seen].filter(([, n]) => n > 2).map(([k]) => k));
}

function lowerNote(r: SlideRead, n: number, repeated: ReadonlySet<string>): LayoutNote[] {
  // A slide of one piece, a title or a section's head, is meant to stand alone.
  if (measured(r).filter((p) => r.placed.located.has(p.anchor)).length < 2) return [];
  const bottom = ownBottom(r, repeated);
  if (bottom === null) return [];
  const empty = (r.page.h - bottom) / r.page.h;
  if (empty < LOWER_EMPTY) return [];
  const pct = Math.round(empty * 100);
  return [
    {
      kind: "empty_lower_part",
      page: n,
      text: `slide ${n}: its own content ends ${100 - pct}% of the way down, so its lower ${pct}% is empty`,
    },
  ];
}

/** A line that stands on the slide's upper or lower edge with more than this beyond it, in points, is cut there. */
const EDGE_SLACK = 2;

function offSlide(r: SlideRead, n: number): LayoutNote[] {
  const p = r.page;
  const sides = [
    ...(p.cut.length === 0 ? [] : [p.cut.some((c) => c.x1 > p.w) ? "right" : "left"]),
    ...(r.lines.some((l) => l.rect.top < -EDGE_SLACK && l.rect.bottom > 0) ? ["upper"] : []),
    ...(r.lines.some((l) => l.rect.top < p.h && l.rect.bottom > p.h + EDGE_SLACK) ? ["lower"] : []),
  ];
  return sides.map((side) => ({
    kind: "past_page_edge",
    page: n,
    text: `slide ${n}: text runs off the slide's ${side} edge, where it is cut off`,
  }));
}

/** Each note's `page` is the PDF page, for its image; its text names the slide by its number in the deck. */
export function deckNotes(reads: readonly SlideRead[]): LayoutNote[] {
  const repeated = repeatedObjects(reads);
  return reads.flatMap((r) => {
    const n = r.slide?.number ?? r.page.page;
    const notes = [
      ...boxNotes(r, n),
      ...overlapNotes(r, n),
      ...lowerNote(r, n, repeated),
      ...offSlide(r, n),
    ];
    return notes.map((note) => ({ ...note, page: r.page.page }));
  });
}
