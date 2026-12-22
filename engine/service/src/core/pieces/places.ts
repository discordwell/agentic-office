// Place classes: for each master, layout and placeholder name, the declared place is the layout's box. When K1 slides
// of the layout put that placeholder somewhere and K2 of them agree within K3 on every edge, that box is the habit.
// The title, subtitle and content placeholders that hold text have places, and so does a table in a content
// placeholder, whose place is its top left; a picture or chart fills its frame its own way, so it has none. A table is
// as tall as its rows, so where its placeholder holds text on other slides its box makes no habit of the place; nor does a
// takeaway right under a table (under-table.ts), which is at its place there.
import type { PlaceClass, PlaceholderName } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";
import { inheritedBox } from "../pml/match.ts";
import {
  layoutOf,
  masterOf,
  matchPlaceholder,
  placeholderName,
  type DeckModel,
  type PieceModel,
  type SlideModel,
} from "../pml/index.ts";
import type { Lot } from "./classes.ts";
import {
  HABIT_MIN_SLIDES,
  HABIT_SHARE,
  PLACE_DEPARTS,
  PLACE_SAME,
  SMALL_DECK,
} from "./thresholds.ts";
import { underBlock } from "./under-table.ts";

export interface PlaceInfo extends PlaceClass {
  /** Compare the top left only: a table grows with its rows. */
  readonly topLeft: boolean;
}

export interface Placed {
  readonly slideIndex: number;
  readonly slide: SlideModel;
  /** The piece's spTree path: places are for top-level pieces. */
  readonly path: readonly [number];
  readonly piece: PieceModel;
  readonly name: PlaceholderName;
  readonly key: string;
}

const PLACED_TYPES: ReadonlySet<string> = new Set(["title", "ctrTitle", "subTitle", "body", "obj"]);

function placeable(p: PieceModel): boolean {
  const t = p.placeholder?.type;
  if (t === undefined || p.boxFrom === "none") return false;
  if (p.kind === "table") return true;
  return p.kind === "text" && PLACED_TYPES.has(t);
}

export function placedPieces(deck: DeckModel): Placed[] {
  return deck.slides.flatMap((slide, slideIndex) =>
    slide.pieces.flatMap((piece, i): Placed[] => {
      if (!placeable(piece)) return [];
      const name = placeholderName(deck, slide, piece);
      if (name === null) return [];
      return [
        {
          slideIndex,
          slide,
          path: [i],
          piece,
          name,
          key: `${slide.master}|${slide.layout}|${name}`,
        },
      ];
    }),
  );
}

const near = (a: Box, b: Box, tol: number, topLeft: boolean): boolean =>
  Math.abs(a.x - b.x) <= tol &&
  Math.abs(a.y - b.y) <= tol &&
  (topLeft || (Math.abs(a.x + a.w - b.x - b.w) <= tol && Math.abs(a.y + a.h - b.y - b.h) <= tol));

/** Whether a piece's box departs from its place by more than K4 on any edge it is compared on; a table's top left. */
export function departsFrom(box: Box, place: PlaceInfo, table: boolean): boolean {
  return !near(box, place.box, PLACE_DEPARTS, table || place.topLeft);
}

export interface PlaceSet {
  readonly places: readonly PlaceInfo[];
  readonly placed: readonly Placed[];
  readonly of: ReadonlyMap<Placed, PlaceInfo>;
}

const cache = new WeakMap<DeckModel, PlaceSet>();

export function placeClasses(deck: DeckModel): PlaceSet {
  const hit = cache.get(deck);
  if (hit !== undefined) return hit;
  const placed = placedPieces(deck);
  const groups = new Map<string, Placed[]>();
  for (const p of placed) groups.set(p.key, [...(groups.get(p.key) ?? []), p]);
  const places: PlaceInfo[] = [];
  const of = new Map<Placed, PlaceInfo>();
  for (const list of groups.values()) {
    const first = list[0];
    if (first === undefined) continue;
    const topLeft = list.every((p) => p.piece.kind === "table");
    const declared = declaredBox(deck, first);
    const habit = deck.slides.length <= SMALL_DECK ? null : habitBox(votersOf(deck, list, topLeft), topLeft);
    const box =
      habit !== null && (declared === null || !near(habit, declared, PLACE_SAME, topLeft))
        ? habit
        : declared;
    if (box === null) continue;
    const layout = layoutOf(deck, first.slide);
    const place: PlaceInfo = {
      master: first.slide.master,
      layout: layout?.name ?? "",
      placeholder: first.name,
      box,
      source: box === declared ? "declared" : "habit",
      slides: new Set(list.map((p) => p.slideIndex)).size,
      topLeft,
    };
    places.push(place);
    for (const p of list) of.set(p, place);
  }
  const out: PlaceSet = { places, placed, of };
  cache.set(deck, out);
  return out;
}

/** The pieces whose boxes make a habit of the place: all of a place of tables, else neither a table nor one under it. */
const votersOf = (deck: DeckModel, list: readonly Placed[], topLeft: boolean): readonly Placed[] =>
  topLeft ? list : list.filter((p) => p.piece.kind !== "table" && !underBlock(deck, p.slide, p.piece));

/** Whether a place is its layout's, or a habit the pieces of `lot` make with no other's vote. */
export function placeOfLot(deck: DeckModel, place: PlaceInfo, lot: Lot): boolean {
  if (place.source !== "habit") return true;
  const { placed, of } = placeClasses(deck);
  const list = placed.filter((p) => of.get(p) === place && lot(p.slideIndex, p.path));
  const box = habitBox(votersOf(deck, list, place.topLeft), place.topLeft);
  return box !== null && near(box, place.box, PLACE_SAME, place.topLeft);
}

function declaredBox(deck: DeckModel, p: Placed): Box | null {
  const ph = p.piece.placeholder;
  if (ph === null) return null;
  const m = matchPlaceholder(layoutOf(deck, p.slide), masterOf(deck, p.slide), ph);
  return inheritedBox(m)?.box ?? null;
}

/** The box K2 of at least K1 slides share within K3, or null. */
function habitBox(list: readonly Placed[], topLeft: boolean): Box | null {
  const boxes = list.map((p) => p.piece.box);
  if (new Set(list.map((p) => p.slideIndex)).size < HABIT_MIN_SLIDES) return null;
  let best: { box: Box; n: number } | null = null;
  for (const b of boxes) {
    const n = boxes.filter((x) => near(x, b, PLACE_SAME, topLeft)).length;
    if (best === null || n > best.n) best = { box: b, n };
  }
  return best !== null && best.n >= HABIT_SHARE * boxes.length ? best.box : null;
}
