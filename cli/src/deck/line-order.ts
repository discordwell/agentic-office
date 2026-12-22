// The order of the lines of a slide's pieces, and of a group's members: what moved is drawn and read in the order of the
// lines, back to front. Cards of a row or a grid whose lines stood in the order of their places change places with it,
// as the first line of a row is its first card: each takes the box of the place its lines now have. Cards whose lines
// stood in another order than their places are put in the lines' order alone, and those with a box typed anew stand as
// typed.
import type { InchBox, PieceNode, SlideDoc } from "@agentic-office/service/ao/deck";
import { change, sameBox, sameInch, type Change } from "./change.ts";
import { keptInOrder } from "./diff-paras.ts";
import type { PieceCtx } from "./diff-piece.ts";
import { alikeTo, rowOf } from "./row-runs.ts";

/** The lines a person moved, told by the one each now stands after: `{a1b2c3} now read after {d4e5f6}`. */
function movedSaid(moved: readonly string[], order: readonly string[]): string {
  const [first, ...more] = moved;
  const before = order[order.indexOf(first ?? "") - 1];
  if (more.length > 0) return `${moved.map((a) => `{${a}}`).join(", ")} now read in their lines' order`;
  return `{${first ?? ""}} now read ${before === undefined ? "first" : `after {${before}}`}`;
}

/** Pieces of one parent in the order of their lines, where one moved: one op, which lists all from the first that moved. */
function inOrder(c: PieceCtx, base: readonly PieceNode[], now: readonly PieceNode[], member: boolean): Change[] {
  const at = new Map(base.map((p, i) => [p.anchor ?? "", i] as const));
  const staying = now.flatMap((p) => (p.anchor !== null && at.has(p.anchor) ? [p.anchor] : []));
  const kept = keptInOrder(staying.map((a) => at.get(a) ?? 0));
  if (kept.size === staying.length) return [];
  const moved = staying.filter((_, i) => !kept.has(i));
  const listed = staying.slice(staying.indexOf(moved[0] ?? ""));
  return [
    change(
      { file: c.file, line: now.find((p) => p.anchor === moved[0])?.line ?? null },
      movedSaid(moved, staying),
      "deck.place",
      {
        targets: listed.map((a) => ({ anchor: a, expect: c.names.get(a) ?? "" })),
        ...(member ? { member } : {}),
        order: "listed",
      },
      listed,
      c.slide,
    ),
  ];
}

export function readingOrder(c: PieceCtx, base: readonly PieceNode[], now: readonly PieceNode[], member = false): Change[] {
  const was = new Map(base.map((p) => [p.anchor ?? "", p] as const));
  return [
    ...inOrder(c, base, now, member),
    ...now.flatMap((n) => readingOrder(c, was.get(n.anchor ?? "")?.members ?? [], n.members, true)),
  ];
}

const along = (axis: "x" | "y") => {
  const other = axis === "x" ? "y" : "x";
  return (p: PieceNode, r: PieceNode): number => {
    const [a, b] = [p.box, r.box];
    if (a === null || b === null) return 0;
    return sameInch(a[other], b[other]) ? a[axis] - b[axis] : a[other] - b[other];
  };
};

/** Whether the pieces stand in this order row by row, or column by column. */
const inPlaces = (ps: readonly PieceNode[]): boolean =>
  (["x", "y"] as const).some((axis) => [...ps].sort(along(axis)).every((p, i) => p === ps[i]));

/** Whether `m` and its like stand in the order of their lines, each in a row, so that a line moved among theirs moves its card. */
export function standInPlaces(members: readonly PieceNode[], m: PieceNode): boolean {
  const cards = alikeTo(members, m);
  return inPlaces(cards) && cards.every((x) => rowOf(members, x).length > 0);
}

/** The box each card of `m`'s row or grid takes from the place of its lines; none where they stay, or one is typed anew. */
function placesOf(m: PieceNode, base: readonly PieceNode[], now: readonly PieceNode[]): (readonly [string, InchBox])[] {
  const cards = alikeTo(base, m);
  if (!standInPlaces(base, m)) return [];
  const pairs = now.flatMap((n) => {
    const b = cards.find((x) => x.anchor === n.anchor);
    return b === undefined ? [] : [{ n, b }];
  });
  if (pairs.some(({ n, b }) => n.box === null || b.box === null || !sameBox(b.box, n.box))) return [];
  const places = cards.filter((x) => pairs.some(({ b }) => b === x));
  return pairs.flatMap(({ n, b }, i) => (places[i] === b || places[i]?.box == null ? [] : [[n.anchor ?? "", places[i].box] as const]));
}

function placed(base: readonly PieceNode[], now: readonly PieceNode[]): readonly PieceNode[] {
  const was = new Map(base.map((p) => [p.anchor ?? "", p] as const));
  return now.map((n) => {
    const b = was.get(n.anchor ?? "");
    if (b === undefined || n.members.length === 0) return n;
    const takes = new Map(b.members.flatMap((m) => placesOf(m, b.members, n.members)));
    const members = placed(b.members, n.members).map((m) => ({ ...m, box: takes.get(m.anchor ?? "") ?? m.box }));
    return { ...n, members };
  });
}

/** The slide with the cards whose lines changed places among each other at the boxes of those places. */
export const cardsPlaced = (base: SlideDoc, now: SlideDoc): SlideDoc => ({ ...now, pieces: placed(base.pieces, now.pieces) });
