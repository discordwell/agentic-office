// Which piece of one slide is which of the other. A program that writes a deck anew gives every piece another id and
// name, and one that takes a piece out can give its id to the next, so neither says by itself that two are one: the
// place, the words, the picture and the placeholder speak too, and the pair with the most in common goes first.
import { bagOf, similarity, type Bag } from "../compare/align.ts";
import { bareBox, type Said } from "./news.ts";
import { plainText } from "../pieces/text.ts";
import { masterType } from "../pml/match.ts";
import type { PieceModel } from "../pml/index.ts";
import { attr, descendants } from "../pml/xml.ts";
import { bytesKey } from "./side.ts";
import type { SideCtx } from "./ctx.ts";

/** A piece where it stands: its path from the top of its slide, and the group it is in. */
export interface PieceAt {
  readonly piece: PieceModel;
  readonly path: readonly number[];
  readonly parent: PieceAt | null;
}

export function piecesIn(pieces: readonly PieceModel[], parent: PieceAt | null = null): PieceAt[] {
  return pieces.flatMap((piece, k) => {
    const at: PieceAt = { piece, path: [...(parent?.path ?? []), k], parent };
    return [at, ...piecesIn(piece.children, at)];
  });
}

export const wordsIn = (p: PieceModel): string =>
  [
    ...(p.text?.paragraphs ?? []).map(plainText),
    ...(p.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => c.text.paragraphs.map(plainText))),
  ].join(" ");

const A16 = "http://schemas.microsoft.com/office/drawing/2014/main";

interface Traits {
  readonly at: PieceAt;
  readonly element: string;
  readonly words: Bag;
  readonly image: string | null;
  readonly made: string | null;
}

const ELEMENT: Partial<Record<PieceModel["kind"], string>> = { text: "shape", other: "shape", media: "picture" };

function traitsOf(side: SideCtx, at: PieceAt): Traits {
  const { piece } = at;
  const t = side.tokens(piece.src.part);
  // A group's own mark is the first in it: its members' come after its own properties.
  const own = piece.children[0]?.src.token ?? t.count;
  const id = descendants(t, piece.src.token, "creationId", A16)[0];
  return {
    at,
    element: ELEMENT[piece.kind] ?? piece.kind,
    words: bagOf(piece.kind === "group" ? piecesIn(piece.children).map((c) => wordsIn(c.piece)).join(" ") : wordsIn(piece)),
    image: piece.picture?.media == null ? null : bytesKey(side.s.doc, piece.picture.media),
    made: id === undefined || id > own ? null : (attr(t, id, "id") ?? null),
  };
}

/** How alike two places are, from 0 to 1: how much of both they share, or how near they lie. */
function nearness(a: PieceModel["box"], b: PieceModel["box"]): number {
  const off = Math.abs(a.x - b.x) + Math.abs(a.y - b.y) + Math.abs(a.w - b.w) + Math.abs(a.h - b.h);
  return Math.max(0, 1 - off / (4 * 914_400));
}

/** What two pieces have in common, in points; below `ENOUGH` they are two pieces. */
function alike(x: Traits, y: Traits, sameIds: boolean): number {
  if (x.element !== y.element) return 0;
  const [a, b] = [x.at.piece, y.at.piece];
  let n = 0.5;
  if (x.made !== null && y.made !== null) n += x.made === y.made ? 6 : -4;
  if (sameIds && a.fileId === b.fileId) n += 3;
  if (a.name === b.name && a.name !== "") n += 1;
  if (a.placeholder !== null && b.placeholder !== null)
    n += a.placeholder.type === b.placeholder.type && a.placeholder.idx === b.placeholder.idx ? 3 : masterType(a.placeholder.type) === masterType(b.placeholder.type) ? 2 : -1;
  else if (a.placeholder !== null || b.placeholder !== null) n -= sameIds ? 1.5 : 0.5;
  if (x.element !== "shape") n += 1;
  const shared = x.words.size > 0 && y.words.size > 0 ? similarity(x.words, y.words) : null;
  if (shared !== null) n += 4 * shared;
  // A new box may be given the id of one that is gone: with another name, and other words or another form, it is that one no more.
  const isOther = shared === 0 || (x.words.size === 0) !== (y.words.size === 0) || a.geometry !== b.geometry;
  if (isOther && a.name !== b.name) n -= 1.5;
  if (x.words.size === 0 && y.words.size === 0) n += 0.5;
  if (x.image !== null && y.image !== null) n += x.image === y.image ? 3 : 0;
  if (a.geometry === b.geometry && a.geometry !== null) n += 0.5;
  if ((x.at.parent === null) === (y.at.parent === null)) n += 0.25;
  return n + 2.5 * nearness(a.box, b.box);
}
const ENOUGH = 3.5;

/** Pieces of `a` by those of `b` they are. `sameIds`: the two decks count their shapes alike. */
export function pairPieces(a: SideCtx, b: SideCtx, xs: readonly PieceAt[], ys: readonly PieceAt[], sameIds: boolean, news: Said | null): Map<PieceAt, PieceAt> {
  const pairs = new Map<PieceAt, PieceAt>();
  const [restA, restB] = [new Set(xs), new Set(ys)];
  const take = (x: PieceAt, y: PieceAt): void => {
    pairs.set(x, y);
    restA.delete(x);
    restB.delete(y);
  };
  if (sameIds) {
    // A piece written alike to the letter, its id in it, is the same one.
    const source = (side: SideCtx, p: PieceAt): string => side.tokens(p.piece.src.part).source.slice(p.piece.src.from, p.piece.src.to);
    const by = new Map(ys.map((y) => [source(b, y), y] as const));
    for (const x of xs) {
      const y = by.get(source(a, x));
      if (y !== undefined && restB.has(y)) take(x, y);
    }
  }
  // Two that are alike to the letter but for their ids, and no third, are one, whatever other piece has such an id.
  const bare = (side: SideCtx, p: PieceAt): string => side.tokens(p.piece.src.part).source.slice(p.piece.src.from, p.piece.src.to).replace(/<p:cNvPr id="\d+"/gu, "");
  for (const y of news === null ? [] : [...restB]) {
    const was = news?.was.get(bareBox(b, y));
    const x = was === undefined ? undefined : [...restA].find((p) => bareBox(a, p) === was);
    if (x !== undefined) take(x, y);
    else if (news?.added.has(bareBox(b, y)) === true) restB.delete(y);
  }
  const [as, bs] = [Map.groupBy(restA, (p) => bare(a, p)), Map.groupBy(restB, (p) => bare(b, p))];
  for (const [said, [x, ...more]] of as) {
    const [y, ...others] = bs.get(said) ?? [];
    if (x !== undefined && y !== undefined && more.length + others.length === 0) take(x, y);
  }
  const [left, right] = [[...restA].map((p) => traitsOf(a, p)), [...restB].map((p) => traitsOf(b, p))];
  const scored = left.flatMap((x, i) =>
    right.flatMap((y, j) => {
      const n = alike(x, y, sameIds);
      return n < ENOUGH ? [] : [{ x: x.at, y: y.at, n, off: Math.abs(i - j) }];
    }),
  );
  scored.sort((p, q) => q.n - p.n || p.off - q.off);
  for (const { x, y } of scored) if (restA.has(x) && restB.has(y)) take(x, y);
  return pairs;
}
