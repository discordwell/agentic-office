// Where a new table or new shapes go when the call sends no box: the place of the empty content placeholder the
// call names or the slide holds, obj before tbl before body, which they then take; else the master's content
// area, its body placeholder's box. A box sent over the slide's empty content placeholder is kept, and that
// placeholder goes, so the slide keeps no empty placeholder under the new piece; the piece takes no p:ph of it, so its
// box is its own and no layout's place. New shapes, tables and charts take the largest part of that place no other piece's
// ink reaches that they fit (clearOf), and are refused where none is large enough for them.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { fitSlide, intersect, isBackground, type PieceExtent } from "../fit/index.ts";
import { masterOf, type PieceModel } from "../pml/index.ts";
import { starterSlide, UNDER_TITLE } from "../pieces/under-title.ts";
import { unitAt, type Unit } from "./units.ts";
import type { DeckWork } from "./work.ts";

export type SlideUnit = Extract<Unit, { kind: "slide" }>;
export type PieceUnit = Extract<Unit, { kind: "piece" | "member" }>;

const CONTENT: readonly string[] = ["obj", "tbl", "body"];
export const isEmptyContent = (p: PieceModel, types: readonly string[] = CONTENT): boolean =>
  p.kind === "text" &&
  p.placeholder !== null &&
  types.includes(p.placeholder.type) &&
  (p.text?.paragraphs.every((x) =>
    x.runs.every((r) => r.kind === "text" && r.text.trim() === ""),
  ) ??
    true);

/** The slide's empty placeholder of the first of `types` it holds: obj before tbl before body by default. */
export function emptyContent(
  w: DeckWork,
  s: SlideUnit,
  types: readonly string[] = CONTENT,
): PieceUnit | null {
  const at = types.flatMap((type) =>
    s.slide.pieces.flatMap((p, i) =>
      isEmptyContent(p, types) && p.placeholder?.type === type ? [i] : [],
    ),
  )[0];
  const anchor = at === undefined ? null : w.bound.anchorOf(s.slide.key, "piece", [at]);
  const u = anchor === null ? null : unitAt(w.bound, anchor);
  return u?.ok === true && u.value.kind === "piece" ? u.value : null;
}

export function slideOf(w: DeckWork, u: Unit): SlideUnit | null {
  const anchor = w.bound.anchorOf(u.slide.key, "slide", []);
  const r = anchor === null ? null : unitAt(w.bound, anchor);
  return r?.ok === true && r.value.kind === "slide" ? r.value : null;
}

export interface Placed {
  readonly slide: SlideUnit;
  /** The empty placeholder whose place it takes, or that goes under a box sent; null for the content area. */
  readonly placeholder: PieceUnit | null;
  /** It takes `placeholder`'s p:ph, as PowerPoint fills one: not in a box sent. */
  readonly ph: boolean;
  readonly box: Box;
  readonly where: string;
  /** The box is a part of the place that other pieces' ink leaves free (freeParts). */
  readonly narrowed: boolean;
}

/**
 * The place under the slide's title, in a deck of ao's own starter: its content starts right under a title of one
 * line, so under one of two a table's header or a card would touch the words, and starts lower.
 */
export function underTitle(w: DeckWork, s: SlideUnit, box: Box): Box {
  const { deck } = w.state;
  const titles = s.slide.pieces.map((p) => p.placeholder?.type === "title");
  if (!titles.includes(true) || !starterSlide(deck, s.slide)) return box;
  const ends = fitSlide(deck, s.slide, w.ctx.fonts).pieces.flatMap((e) =>
    e.ink !== null && e.path.length === 1 && titles[e.path[0] ?? -1] === true && intersect(e.ink, { ...box, y: 0 as Emu }) !== null
      ? [e.ink.y + e.ink.h]
      : [],
  );
  const y = Math.max(box.y, ...ends.filter((end) => end <= box.y).map((end) => end + UNDER_TITLE));
  return { ...box, y: y as Emu, h: (box.h - (y - box.y)) as Emu };
}

/** Where a piece the call places goes, or null when the call names neither a slide nor an empty content placeholder. */
export function placeOf(
  w: DeckWork,
  u: Unit,
  sent: Box | null,
  types: readonly string[] = CONTENT,
): Placed | "wrong" | "none" {
  const slide = slideOf(w, u);
  if (slide === null) return "wrong";
  if (u.kind === "piece" && isEmptyContent(u.piece, types))
    return {
      slide,
      placeholder: u,
      ph: true,
      box: sent ?? underTitle(w, slide, u.piece.box),
      where: "in the content placeholder",
      narrowed: false,
    };
  if (u.kind !== "slide") return "wrong";
  const ph = emptyContent(w, slide, types);
  if (sent !== null) {
    const under = ph !== null && w.ctx.onlyAsked !== true && intersect(sent, ph.piece.box) !== null ? ph : null;
    return { slide, placeholder: under, ph: false, box: sent, where: "in the box sent", narrowed: false };
  }
  if (ph !== null)
    return {
      slide,
      placeholder: ph,
      ph: true,
      box: underTitle(w, slide, ph.piece.box),
      where: "in the content placeholder",
      narrowed: false,
    };
  const area = masterOf(w.state.deck, u.slide)?.placeholders.find((p) => p.type === "body")?.box;
  return area == null
    ? "none"
    : { slide, placeholder: null, ph: false, box: area, where: "in the content area", narrowed: false };
}

/** What a refusal asks for when other pieces' ink leaves new pieces too little of their place. */
export const CROWDED =
  "fewer or shorter pieces, the words in their way shortened or moved, or the pieces on a slide of their own";

/** Each piece's ink as the fit measures it, a group's member by member. */
const inksOf = (es: readonly PieceExtent[]): Box[] =>
  es.flatMap((e) => (e.members.length > 0 ? inksOf(e.members) : e.ink === null ? [] : [e.ink]));

/** The spans from `from` to `to` that none of `inked` reaches, each `gap` clear of them. */
function gaps(
  inked: readonly (readonly [number, number])[],
  from: number,
  to: number,
  gap: number,
): [number, number][] {
  const out: [number, number][] = [];
  let at = from;
  for (const [a, b] of [...inked].sort((x, y) => x[0] - y[0])) {
    out.push([at, a - gap]);
    at = Math.max(at, b + gap);
  }
  out.push([at, to]);
  return out.filter(([a, b]) => b > a);
}

/** A place freeParts narrows: its slide, its box, and the placeholder that the new piece takes, whose text is not ink. */
export type FreeAt = Pick<Placed, "slide" | "box"> & {
  readonly placeholder: Pick<PieceUnit, "path"> | null;
};

/**
 * The parts of a placed area new pieces may take, largest first: each band across its whole width, or column down its
 * whole height, that holds no ink of the slide's other pieces and keeps `gap` from it (of two as large, a band, the
 * upper or left one); the area itself alone when no ink reaches it; none when no part is left. Ink is the fit's: the
 * lines a text covers, the whole box of a picture, chart, table, or filled or outlined shape. The placeholder the
 * pieces take and a backdrop behind the slide hold none.
 */
export function freeParts(w: DeckWork, at: FreeAt, gap: number): readonly Box[] {
  const deck = w.state.deck;
  const size = { cx: deck.size.cx, cy: deck.size.cy };
  const taken = at.placeholder?.path.join(",");
  const a = at.box;
  const others = fitSlide(deck, at.slide.slide, w.ctx.fonts).pieces.filter(
    (p) => p.path.join(",") !== taken && !isBackground(p, size),
  );
  const hits = inksOf(others).flatMap((b) => {
    const i = intersect(a, b);
    return i === null ? [] : [i];
  });
  if (hits.length === 0) return [a];
  const parts: Box[] = [
    ...gaps(
      hits.map((i) => [i.y, i.y + i.h] as const),
      a.y,
      a.y + a.h,
      gap,
    ).map(([y0, y1]) => ({
      ...a,
      y: y0 as Emu,
      h: (y1 - y0) as Emu,
    })),
    ...gaps(
      hits.map((i) => [i.x, i.x + i.w] as const),
      a.x,
      a.x + a.w,
      gap,
    ).map(([x0, x1]) => ({
      ...a,
      x: x0 as Emu,
      w: (x1 - x0) as Emu,
    })),
  ];
  // A stable sort keeps the band, the upper or left one, first among parts as large.
  return parts.sort((x, y) => y.w * y.h - x.w * x.h);
}

const inches = (e: number): string => (e / 914_400).toFixed(2);

/** The space kept between a new piece and the slide's other pieces' ink: the composer's gap between pieces. */
export const CLEAR: number = Math.round(0.25 * 914_400);

/** The parts of the place that no other piece's ink reaches, largest first; or the refusal when none is left. */
export function clearParts(w: DeckWork, at: Placed, index: number): readonly [Placed, ...Placed[]] | RefusalReason {
  const boxes = freeParts(w, at, CLEAR);
  if (boxes[0] === at.box) return [at];
  const [first, ...rest] = boxes.map((box) => ({
    ...at,
    box,
    where: `${at.where}, in its part clear of the slide's other pieces (y ${inches(box.y)} to ${inches(box.y + box.h)} in)`,
    narrowed: true,
  }));
  if (first === undefined)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}]`,
          problem: `other pieces' ink leaves no part ${at.where} free`,
          expected: CROWDED,
          didYouMean: null,
        },
      ],
    };
  return [first, ...rest];
}

/**
 * The place's part that no other piece's ink reaches: the largest that `fits` holds, else the largest, which the
 * caller refuses with its own measure; or the refusal when no part is left.
 */
export function clearOf(
  w: DeckWork,
  at: Placed,
  index: number,
  fits: (p: Placed) => boolean = () => true,
): Placed | RefusalReason {
  const parts = clearParts(w, at, index);
  return "code" in parts ? parts : (parts.find(fits) ?? parts[0]);
}

/**
 * The refusal of a new piece that needs `need` EMU of height, and `wide` of width, where the part of its place left
 * free, `b`, has less.
 */
export function crowdedBy(
  b: Box,
  index: number,
  what: string,
  need: number,
  wide = 0,
): RefusalReason {
  const problem =
    b.h >= need && b.w < wide
      ? `${what} needs ${inches(wide)} in of width, and the slide's other pieces leave a part ${inches(b.w)} in wide free (x ${inches(b.x)} to ${inches(b.x + b.w)} in)`
      : `${what} needs ${inches(need)} in, and the slide's other pieces leave ${inches(b.h)} in of its place free (y ${inches(b.y)} to ${inches(b.y + b.h)} in)`;
  return {
    code: "invalid_input",
    issues: [{ path: `ops[${index}]`, problem, expected: CROWDED, didYouMean: null }],
  };
}
