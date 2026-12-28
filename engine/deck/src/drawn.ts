// Where a piece's words or picture are drawn, from the engine's own fit of the slide: a text piece's lines' area with
// their bullets, which its inset and its anchor move off its box, else a picture's, chart's or table's box. A piece
// drawn within a quarter inch of a slide's edge, or past it, says so on its line in inches, so a margin can be kept
// without measuring a drawing.
import type { OpenDocument, PieceView } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { fitSlide, packMetrics, union, type PieceExtent } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { blankOf, type Columns, type MeanColour } from "./ink.ts";
import { boxesMeet, drawingsBehind, overFacts, type Drawing } from "./over.ts";
import { underFacts, type UnderCtx } from "./under.ts";
import { unsureFacts, type Unsure } from "./unsure.ts";

/** A quarter inch: a piece drawn nearer an edge than this is named with its distance to it. */
const NEAR = 228_600;
const inch = (emu: number): string => (emu / 914_400).toFixed(2);
const boxText = (b: Box): string => `x ${inch(b.x)} y ${inch(b.y)} w ${inch(b.w)} h ${inch(b.h)}`;

function edges(b: Box, cx: number, cy: number, near: number = NEAR): string[] {
  const sides: [string, number][] = [
    ["left", b.x],
    ["top", b.y],
    ["right", cx - b.x - b.w],
    ["bottom", cy - b.y - b.h],
  ];
  return sides
    .filter(([, d]) => d < near)
    .map(([side, d]) =>
      d < 0 ? `${inch(-d)} in past the ${side} edge` : `${inch(d)} in from the ${side} edge`,
    );
}

interface Ctx {
  readonly deck: DeckModel;
  /** An image part's ink by column, or null for one that cannot be read. */
  readonly ink: (part: string) => Columns | null;
}

/** A picture's ink on the slide: its frame less the image's blank sides, through its crop; null when unknown. */
function inkOf(c: Ctx, p: PieceModel): Box | null {
  const media = p.picture?.media;
  if (p.kind !== "picture" || p.rotation !== 0 || media == null) return null;
  const columns = c.ink(media);
  const blank = columns === null ? null : blankOf(columns);
  if (blank === null || p.picture === null) return null;
  const { crop } = p.picture;
  const span = (lo: number, hi: number, cutLo: number, cutHi: number): [number, number] => {
    const [u0, u1] = [cutLo / 100_000, 1 - cutHi / 100_000];
    const f = (v: number): number => Math.min(1, Math.max(0, (v - u0) / (u1 - u0)));
    return [f(lo), f(1 - hi)];
  };
  let [x0, x1] = span(blank.l, blank.r, crop.l, crop.r);
  let [y0, y1] = span(blank.t, blank.b, crop.t, crop.b);
  if (p.flipH) [x0, x1] = [1 - x1, 1 - x0];
  if (p.flipV) [y0, y1] = [1 - y1, 1 - y0];
  const b = p.box;
  return {
    x: Math.round(b.x + x0 * b.w) as Emu,
    y: Math.round(b.y + y0 * b.h) as Emu,
    w: Math.round((x1 - x0) * b.w) as Emu,
    h: Math.round((y1 - y0) * b.h) as Emu,
  };
}

const sameAs = (a: Box, b: Box): boolean =>
  [a.x - b.x, a.y - b.y, a.w - b.w, a.h - b.h].every((d) => Math.abs(d) < 9_144);

/** A picture's ink, where it is not its whole frame; null for any other piece, or one whose ink is unknown. */
function inkApart(deck: DeckModel, ink: (part: string) => Columns | null, p: PieceModel): Box | null {
  const box = inkOf({ deck, ink }, p);
  return box === null || sameAs(box, p.box) ? null : box;
}

/** The fact a piece's line takes, or null when it is drawn a quarter inch or more inside every edge. */
function factOf(c: Ctx, e: PieceExtent, p: PieceModel): string | null {
  const { cx, cy } = c.deck.size;
  // The lines that hold words, each from its bullet: a trailing empty paragraph draws nothing.
  const text = union(e.words) ?? e.text;
  const area = text ?? (e.content ? e.box : null);
  if (area === null) return null;
  const near = edges(area, cx, cy);
  if (near.length === 0) return null;
  if (text !== null) return `words drawn at ${boxText(area)}, ${near.join(", ")}`;
  const ink = inkOf(c, p);
  if (ink === null || sameAs(ink, area)) return `drawn ${near.join(", ")}`;
  const inkNear = edges(ink, cx, cy);
  return `drawn ${near.join(", ")}; its ink at ${boxText(ink)}, ${inkNear.length === 0 ? "a quarter inch or more inside every edge" : inkNear.join(", ")}`;
}

/** A table's rows' own heights, where its frame is taller than they are: the height a save refits the frame to. */
function rowsFact(p: PieceModel): string[] {
  const tall = p.table?.rows.reduce((sum, row) => sum + row.h, 0) ?? null;
  return tall !== null && p.box.h - tall > 45_720 ? [`rows ${inch(tall)} in high`] : [];
}

/** Another piece as what a line more may run over: its words' lines, else a picture's ink or a kept piece's frame. */
function drawingOf(c: Ctx, m: PieceModel, e: PieceExtent, anchor: string | null): Drawing | null {
  const name = anchor === null ? "another piece" : `{${anchor}}`;
  const spans =
    (boxes: readonly Box[]): Drawing["under"] =>
    (x0, x1) => {
      const hit = boxes.filter((b) => x1 > b.x && x0 < b.x + b.w);
      if (hit.length === 0) return null;
      return {
        top: Math.min(...hit.map((b) => b.y)),
        bottom: Math.max(...hit.map((b) => b.y + b.h)),
      };
    };
  const lines = e.words.length > 0 ? e.words : e.text === null ? [] : [e.text];
  const words = union(lines);
  if (words !== null)
    return {
      box: words,
      what: `the words of ${name}`,
      under: spans(lines),
      meets: boxesMeet(lines),
    };
  if (!e.content) return null;
  const box = inkOf(c, m) ?? e.box;
  return { box, what: name, under: spans([box]), meets: boxesMeet([box]) };
}

export type Placed = [PieceModel, number[], PieceExtent | undefined];

/** Words of a piece drawn on this band, by its anchor: they run past its foot, and what keeps them on it. */
const PAST_BAND = /^words run \d+\.\d\d in past the foot of the band they are drawn on, \{([a-z0-9]+)\}/u;

/** Words this little past a side of their band are still on it to a viewer, as less than this makes no overlap. */
const BESIDE = 45_720;

/** Words that run past the foot of the band they are drawn on: by how much, the height they need on it, and what the piece's line says. */
export interface PastBand {
  readonly band: string;
  readonly by: number;
  readonly needs: number;
  readonly fact: string;
}
/**
 * The fact of piece i's words whose top lies on a wordless filled shape behind them that spans them, their band, and
 * that run past its foot: moving them clears the band, so what keeps them on it is named instead; a taller band only
 * where it would run onto no piece it is clear of now, as the next lane of a lane diagram.
 */
export function pastBand(all: readonly Placed[], i: number, anchorOf: (p: PieceModel) => string | null): PastBand | null {
  const words = union(all[i]?.[2]?.words ?? []);
  if (words === null) return null;
  for (const [m, , e] of all.slice(0, i).reverse()) {
    if (e === undefined || m.kind !== "shape" || !e.opaque || !e.backdrop || e.text !== null || e.content) continue;
    const b = e.box;
    if (words.y < b.y || words.y >= b.y + b.h || b.x - words.x > BESIDE || words.x + words.w - (b.x + b.w) > BESIDE) continue;
    const past = words.y + words.h - (b.y + b.h);
    const name = anchorOf(m);
    if (past < 9_144 || name === null) return null;
    const told = (fact: string): PastBand => ({ band: name, by: past, needs: words.y + words.h - b.y, fact });
    const runs = `words run ${inch(past)} in past the foot of the band they are drawn on, {${name}}`;
    const foot: Box = { x: b.x, y: (b.y + b.h) as Emu, w: b.w, h: past as Emu };
    const onto = all.find(
      ([o, , x], k) =>
        k !== i && o !== m && o.kind !== "group" && x !== undefined && meets(x.box, foot) && !meets(x.box, b),
    );
    if (onto === undefined)
      return told(`${runs}; a band ${inch(past)} in taller or a smaller size keeps them on it`);
    const other = anchorOf(onto[0]);
    return told(`${runs}; a smaller size keeps them on it, as a band ${inch(past)} in taller would run onto ${other === null ? "another piece" : `{${other}}`}`);
  }
  return null;
}

/** A slide's fit: its pieces in drawing order, back to front, members after their group, each with its extent. */
export interface SlideFit {
  readonly slide: SlideModel;
  readonly fit: ReturnType<typeof fitSlide>;
  readonly all: readonly Placed[];
}

/** Each slide of a deck fitted, with the anchor its folder names a piece by. */
export interface DrawnDeck {
  readonly deck: DeckModel;
  readonly doc: OpenDocument;
  readonly fits: readonly (SlideFit | null)[];
  readonly ink: (part: string) => Columns | null;
  readonly anchorOf: (p: PieceModel) => string | null;
}

/** Slide i fitted once, for every fact its pieces' lines take. */
export function slideFit(deck: DeckModel, i: number): SlideFit | null {
  const slide = deck.slides[i];
  if (slide === undefined) return null;
  const fit = fitSlide(deck, slide, packMetrics());
  return { slide, fit, all: withExtents(slide.pieces, fit.pieces) };
}

/** A slide's pieces, members included, each with its path and the fit's extent of it. */
function withExtents(pieces: readonly PieceModel[], extents: readonly PieceExtent[]): Placed[] {
  const byPath = new Map<string, PieceExtent>();
  const walk = (es: readonly PieceExtent[]): void => {
    for (const e of es) {
      byPath.set(e.path.join("."), e);
      walk(e.members);
    }
  };
  walk(extents);
  const all: Placed[] = [];
  const visit = (ps: readonly PieceModel[], path: readonly number[]): void =>
    ps.forEach((p, k) => {
      all.push([p, [...path, k], byPath.get([...path, k].join("."))]);
      visit(p.children, [...path, k]);
    });
  visit(pieces, []);
  return all;
}

/**
 * Each piece of slide i, members included, whose ink lies within `near` EMU of an edge or past it, with where: its
 * words' lines, else a picture's ink, else its frame.
 */
export function nearEdges(
  deck: DeckModel,
  i: number,
  ink: (part: string) => Columns | null,
  near: number,
): Map<PieceModel, string> {
  const out = new Map<PieceModel, string>();
  const sf = slideFit(deck, i);
  if (sf === null) return out;
  const c: Ctx = { deck, ink };
  const { cx, cy } = deck.size;
  for (const [p, , e] of sf.all) {
    if (e === undefined || p.kind === "group") continue;
    const words = union(e.words) ?? e.text;
    const area = words ?? (e.content ? (inkOf(c, p) ?? e.box) : null);
    const sides = area === null ? [] : edges(area, cx, cy, near);
    if (area !== null && sides.length > 0)
      out.set(p, `${words === null ? "ink" : "words"} at ${boxText(area)}, ${sides.join(", ")}`);
  }
  return out;
}

/**
 * Each piece of slide i drawn near an edge, with its words over or near what the layout or master draws (over.ts) or
 * under a piece drawn in front of them (under.ts), members included, with its line's facts, and a piece whose breaks are
 * unsure with where a line more would put its words (unsure.ts). `ink`: an image part's ink by column; `pixels`: its
 * mean colour over a region; `anchorOf`: the anchor the folder names a piece by.
 */
export function drawnFacts(
  deck: DeckModel,
  sf: SlideFit,
  ink: (part: string) => Columns | null,
  pixels: (part: string) => MeanColour | null,
  anchorOf: (p: PieceModel) => string | null,
): Map<PieceModel, string[]> {
  const out = new Map<PieceModel, string[]>();
  const { slide, fit, all } = sf;
  const c: Ctx = { deck, ink };
  const bodies = new Map(
    fit.bodies.flatMap((b) => (b.cell === undefined ? [[b.path.join("."), b] as const] : [])),
  );
  const drawings = all.flatMap(([p, , e]): [PieceModel, Drawing][] => {
    const d = e === undefined || p.kind === "group" ? null : drawingOf(c, p, e, anchorOf(p));
    return d === null ? [] : [[p, d]];
  });
  const u: Unsure = {
    deck,
    slide,
    behind: drawingsBehind(deck, slide, ink),
    others: (p) => drawings.flatMap(([m, d]) => (m === p ? [] : [d])),
  };
  const under: UnderCtx = { slide, all, flags: fit.overlaps, pixels, anchorOf };
  for (const [i, [p, path, e]] of all.entries()) {
    const edge = e === undefined ? null : factOf(c, e, p);
    const body = bodies.get(path.join("."));
    const band = pastBand(all, i, anchorOf);
    const facts = [
      ...rowsFact(p),
      ...(edge === null ? [] : [edge]),
      ...(band === null ? [] : [band.fact]),
      ...(e === undefined ? [] : overFacts(deck, slide, p, e, u.behind)),
      ...underFacts(under, i),
      ...(e === undefined || body === undefined ? [] : unsureFacts(u, p, body, e)),
    ];
    if (facts.length > 0) out.set(p, facts);
  }
  return out;
}

const meets = (a: Box, b: Box): boolean =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 9_144 &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 9_144;

/**
 * Whether a piece's ⚑ is one to answer as the engine says it: a picture's frame past an edge or over another piece is
 * none where its ink lies inside the slide, or clear of the other piece (its ink, if a picture, else its frame); words
 * over the band they are drawn on are none, their fact says how far they run past its foot (`drawn`).
 */
export function inkSeen(
  deck: DeckModel,
  pairs: readonly (readonly [PieceView, PieceModel, ...unknown[]])[],
  ink: (part: string) => Columns | null,
  drawn: ReadonlyMap<PieceModel, readonly string[]>,
): (v: PieceView, f: PieceView["flags"][number]) => boolean {
  const bands = new Map(
    pairs.map(([v, m]) => [v.anchor, (drawn.get(m) ?? []).map((x) => PAST_BAND.exec(x)?.[1])] as const),
  );
  const models = new Map<string, PieceModel>(pairs.map(([v, m]) => [v.anchor, m] as const));
  const inks = new Map<string, Box | null>();
  // A picture is read where a flag asks for its ink.
  const inkIn = (a: string): Box | null => {
    const m = models.get(a);
    if (m !== undefined && !inks.has(a)) inks.set(a, inkApart(deck, ink, m));
    return inks.get(a) ?? null;
  };
  const { cx, cy } = deck.size;
  return (v, f) => {
    if (f.flag !== "off_slide" && f.flag !== "overlaps") return true;
    const own = inkIn(v.anchor);
    if (f.flag === "off_slide")
      return own === null || f.wholly || own.x < 0 || own.y < 0 || own.x + own.w > cx || own.y + own.h > cy;
    if ((bands.get(v.anchor) ?? []).includes(f.other)) return false;
    const others = inkIn(f.other);
    if (own === null && others === null) return true;
    const [a, b] = [own ?? models.get(v.anchor)?.box, others ?? models.get(f.other)?.box];
    return a === undefined || b === undefined || meets(a, b);
  };
}
