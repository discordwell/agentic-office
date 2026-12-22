// Which of the old deck's cards new ones are drawn as: those of the form the slide is of, else those that stood where the
// new ones go, else the nearest whose parts hold the new cards' lines: a figure where the new cards say figures, a
// heading where they have one, a line of steps for a timeline.
import type { AddShapes, Box, NewShape } from "@agentic-office/types";
import type { CardSlide, LikeDeck, Units } from "../../forms/index.ts";
import { around, IN, sameBox, type Seen } from "../../forms/seen.ts";
import { effectiveRun, layoutOf, type PieceModel } from "../../pml/index.ts";
import type { Placed } from "../content-area.ts";
import type { DeckWork } from "../work.ts";
import { looksOf } from "./lit.ts";
import { toned } from "./mark.ts";
import { leavesOf, type Leaf, type TypeOf } from "./parts.ts";
import { saidIn, slotsOf, uncounted, wordsOf, type Said, type Slot, type SlotRole } from "./slots.ts";

export interface Ctx {
  readonly w: DeckWork;
  readonly op: AddShapes;
  readonly at: Placed;
  readonly lang: string;
}
export interface Card {
  readonly leaves: readonly Leaf[];
  readonly box: Box;
}
/** What stands between the deck's card at `after` and the next: an arrow, a line, a mark. */
export interface Join {
  readonly leaf: Leaf;
  readonly after: number;
}
export interface Taken {
  readonly units: Units;
  /** The deck's cards on the slide taken, in their order. */
  readonly cards: readonly Card[];
  /** The one of them each new card is drawn as, in the new ones' order. */
  readonly drawn: readonly Card[];
  /** The deck dims the cards beside the one it speaks of, and so the new ones no tone sets apart (lit.ts). */
  readonly dims: boolean;
  readonly slots: readonly Slot[];
  readonly said: readonly Said[];
  readonly joins: readonly Join[];
}

/** The size and weight each piece of a slide's words shows and the colour they set, a group's members' too. */
function typesOf({ deck }: LikeDeck, s: Seen): TypeOf {
  const type = new Map<PieceModel, ReturnType<TypeOf>>();
  const walk = (p: PieceModel, path: readonly number[]): void => {
    const para = p.text?.paragraphs.findIndex((x) => x.runs.length > 0) ?? -1;
    const run = p.text?.paragraphs[para]?.runs[0];
    if (run !== undefined) type.set(p, { ...effectiveRun(deck, s.slide, { piece: path }, para, 0), ink: "props" in run ? (run.props.color ?? null) : null });
    p.children.forEach((q, i) => walk(q, [...path, i]));
  };
  walk(s.piece, [s.at]);
  return (p) => type.get(p) ?? { sizePt: 18, bold: false, ink: null };
}

/** The cards of a slide of the old deck, those whose parts are the first one's. */
function cardsOf(like: LikeDeck, { slide, units }: CardSlide): Card[] {
  const source = like.tokens(slide.part);
  const cards = units.units.map((u): Card => {
    const leaves = u.flatMap((s) => leavesOf(source, s.piece, typesOf(like, s)));
    return { leaves, box: around(leaves.map((l) => l.box)) };
  });
  const parts = (c: Card): string => c.leaves.map((l) => `${l.label}${l.words}`).join("|");
  return cards.filter((c) => c.leaves.length > 0 && parts(c) === parts(cards[0] as Card));
}

/** What stands between two cards, where each two have one. */
function joinsOf(like: LikeDeck, { slide, units }: CardSlide): Join[] {
  if (units.joins.length !== units.units.length - 1) return [];
  const source = like.tokens(slide.part);
  const along = units.way === "column" ? "y" : "x";
  return [...units.joins].sort((a, b) => a.box[along] - b.box[along]).flatMap((s, after) => {
    const [leaf, more] = leavesOf(source, s.piece, typesOf(like, s));
    return leaf === undefined || more !== undefined || leaf.picture ? [] : [{ leaf, after }];
  });
}

/** What a slide's cards hold, for the lines new ones are written in. */
export function cardParts(like: LikeDeck, x: CardSlide): SlotRole[] {
  const roles = new Set(slotsOf(cardsOf(like, x).map((c) => c.leaves)).map((s) => s.role));
  return (["count", "stat", "heading", "text"] as const).filter((r) => roles.has(r));
}

/** The old deck's cards the new ones are drawn as: the ones of the form the slide is of, before any others. */
export function takenFrom(c: Ctx, like: LikeDeck, asked: readonly NewShape[], timeline: boolean): Taken | null {
  const { deck } = c.w.state;
  const form = layoutOf(deck, c.at.slide.slide)?.name ?? "";
  const fits = like.cards.flatMap((x) => {
    const { units } = x;
    const cards = cardsOf(like, x);
    const slots = slotsOf(cards.map((x) => x.leaves));
    const shapes = uncounted(slots, asked);
    const said = shapes.map((s) => saidIn(slots, s));
    if (!said.every((y): y is Said => y !== null)) return [];
    const own = x.form === form;
    const figures = shapes.every((s) => wordsOf(s).stat !== null) === slots.some((s) => s.role === "stat");
    const boxed = cards[0]?.leaves.some((l) => !l.words && l.filled && l.box.w > IN) === true;
    const headed = shapes.some((s) => wordsOf(s).heading !== null) && !slots.some((s) => s.role === "heading");
    const score = (own ? 8 : 0) + (sameBox(units.box, c.at.box, 0.15) ? 4 : 0) + (figures ? 3 : 0) + (timeline === !boxed ? 1 : 0) - (headed ? 2 : 0);
    return [{ taken: { units, cards, slots, said, joins: joinsOf(like, x) }, score }];
  });
  const best = fits.sort((a, b) => b.score - a.score)[0]?.taken;
  if (best === undefined) return null;
  const { cards } = best;
  const [looks, apart] = [looksOf(c, cards), toned(c.op)];
  const drawn = asked.map((_, i) => (looks === null ? (cards[i % cards.length] as Card) : apart.size === 0 || apart.has(i) ? looks.lit : looks.dim));
  return { ...best, drawn, dims: looks !== null };
}
