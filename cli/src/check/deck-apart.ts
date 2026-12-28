// Two pieces on one another that the shortest move does not part, as on a full page: the other way that one of them can
// go with nothing in it, else how much smaller the one that is no words has to be, with its new place in inches.
import type { Box } from "@agentic-office/types";
import { pieceWords } from "@agentic-office/service/ao/check";
import { intersect, union } from "@agentic-office/service/core/fit";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import { pairOf } from "@agentic-office/deck/overlaps";
import type { StillFault } from "@agentic-office/service/ao/found";
import { landsClear } from "@agentic-office/deck/found/deck-lands";
import { leaves, type Piece, type Slide } from "@agentic-office/deck/found/drawn-slide";

/** What a fault says where no move is known to part the two. */
export const ELSEWHERE = "move one of the two clear of the other, or make it smaller";

/** How a fault of words under a piece in front of them says what clears it, in the folder's words. */
const COVERED = /\bclear it: .* draws it behind them, and /u;

/** How a fault of a piece in front of words sends it behind them (left-faults.ts). */
const BEHIND = /'s, which draws it behind$/u;

const EMU = 914_400;
/** The gap left between the two, 0.03 in. */
const GAP = 27_432;
/** A piece sent further than this, in inches, stands somewhere else on the slide than its author put it. */
const NEAR = 0.5;
/** A figure keeps at least this much of its size. */
const LEAST = 0.7;
/** Two pieces that share this much of each stand in one place. */
const SAME = 0.8;

const inch = (emu: number): string => (emu / EMU).toFixed(2);
const area = (b: Box): number => b.w * b.h;
const holds = (a: Box, b: Box): boolean => a.x <= b.x && a.y <= b.y && a.x + a.w >= b.x + b.w && a.y + a.h >= b.y + b.h;

interface Side {
  readonly anchor: string;
  readonly piece: Piece;
  /** All that a viewer sees of it. */
  readonly seen: Box;
}

/** A piece of the slide itself, none of a group, whose place is written in the slide's own inches. */
function sideOf(s: Slide, anchor: string): Side | null {
  const path = s.at.get(anchor);
  const own = path?.length === 1 ? s.fit.all.find(([, at]) => at === path) : undefined;
  if (path === undefined || own?.[2] === undefined) return null;
  const seen = union(leaves(s.fit, path).flatMap((l) => l.extent.extent ?? []));
  return seen === null ? null : { anchor, piece: { model: own[0], extent: own[2] }, seen };
}

/** How far a piece goes each way to stand clear of the other, the shortest first, in whole hundredths of an inch. */
function waysOff(from: Box, off: Box): { readonly x: number; readonly y: number; readonly said: string }[] {
  const by = (emu: number): number => Math.ceil(((emu + GAP) / EMU) * 100) / 100;
  const ways = [
    { side: "up", by: by(from.y + from.h - off.y), x: 0, y: -1 },
    { side: "down", by: by(off.y + off.h - from.y), x: 0, y: 1 },
    { side: "left", by: by(from.x + from.w - off.x), x: -1, y: 0 },
    { side: "right", by: by(off.x + off.w - from.x), x: 1, y: 0 },
  ];
  return ways
    .filter((w) => w.by <= NEAR)
    .toSorted((a, b) => a.by - b.by)
    .map((w) => ({ x: w.x * w.by * EMU, y: w.y * w.by * EMU, said: `${w.side} ${w.by.toFixed(2)} in` }));
}

/** The move of `a` that parts it from `b` and sets it on nothing else; null for none so near. */
function moved(d: DrawnDeck, s: Slide, a: Side, b: Side, own: boolean): string | null {
  const way = waysOff(a.seen, b.seen).find((w) => landsClear(d, s, a.anchor, w));
  if (way === undefined) return null;
  const { box } = a.piece.model;
  const [key, edge, was, to] = way.x === 0 ? (["y", "top", box.y, box.y + way.y] as const) : (["x", "left edge", box.x, box.x + way.x] as const);
  return own ? `write \`${key} ${inch(to)}\` for \`${key} ${inch(was)}\`` : `move {${a.anchor}} ${way.said}: its ${edge} at ${inch(to)} in, not ${inch(was)} in`;
}

/** Whether a piece is a figure, which holds no words that a smaller size would push out of it. */
const isFigure = ({ model, extent }: Piece): boolean =>
  (model.kind === "picture" || model.kind === "shape") && extent.words.length === 0 && model.rotation === 0 && !extent.turned;

/** The size and place in which figure `a` ends short of `b`, in its proportions, the edge away from `b` where it is. */
function shrunk(a: Side, b: Side, own: boolean): string | null {
  const over = intersect(a.seen, b.seen);
  if (!isFigure(a.piece) || over === null) return null;
  const { box } = a.piece.model;
  const [tall, wide] = [1 - (over.h + GAP) / box.h, 1 - (over.w + GAP) / box.w];
  const by = Math.max(tall, wide);
  if (by < LEAST) return null;
  const [w, h] = [box.w * by, box.h * by];
  const middle = (at: number, was: number, now: number): number => at + (was - now) / 2;
  const far = (at: number, was: number, now: number, other: number): number => (at + was / 2 > other ? at + was - now : at);
  const x = tall >= wide ? middle(box.x, box.w, w) : far(box.x, box.w, w, b.seen.x + b.seen.w / 2);
  const y = tall >= wide ? far(box.y, box.h, h, b.seen.y + b.seen.h / 2) : middle(box.y, box.h, h);
  return `make ${own ? "it" : `{${a.anchor}}`} ${inch(w)} in wide and ${inch(h)} in high, with its left edge at ${inch(x)} in and its top at ${inch(y)} in, so that the two stand clear`;
}

/** The placeholders that stand on every slide where the layout has them, which make no way for another piece. */
const LAID: ReadonlySet<string> = new Set(["title", "ctrTitle", "subTitle", "dt", "ftr", "sldNum"]);
const stays = ({ piece: { model } }: Side): boolean => LAID.has(model.placeholder?.type ?? "");

/** Whether the two are one piece that stands there twice: the same words in the same place. */
function isTwice(a: Side, b: Side): boolean {
  const over = intersect(a.seen, b.seen);
  const [mine, its] = [a, b].map((x) => pieceWords(x.piece.model));
  return mine !== "" && mine === its && over !== null && area(over) >= SAME * Math.max(area(a.seen), area(b.seen));
}

/** A fault of two pieces that are one twice, said so; one that names no way to part them, with one where the slide has it. */
export function apart(d: DrawnDeck, s: Slide | null, f: StillFault): StillFault {
  if (s === null) return f;
  const own = f.key.split(">")[0] ?? "";
  const other = (pairOf(f.key)?.of ?? "").split(" ").find((a) => a !== own) ?? "";
  const [a, b] = [sideOf(s, own), sideOf(s, other)];
  if (a === null || b === null) return f;
  if (isTwice(a, b)) return { ...f, fix: "it stands there twice: take one of the two out, or give it a place of its own" };
  // A figure drawn behind words that it stands under a part of would run through them still.
  if (BEHIND.test(f.fix)) return { ...f, fix: (holds(a.seen, b.seen) || stays(a) ? null : moved(d, s, a, b, true)) ?? f.fix };
  const covers = COVERED.test(f.fix);
  if (!covers && !f.fix.endsWith(ELSEWHERE)) return f;
  const [mine, its] = [stays(a) ? null : moved(d, s, a, b, true), stays(b) ? null : moved(d, s, b, a, false)];
  const fix = (covers ? (its ?? mine) : (mine ?? its)) ?? shrunk(a, b, true) ?? shrunk(b, a, false) ?? (covers ? `send {${other}} behind its words` : null);
  return fix === null ? f : { ...f, fix };
}
