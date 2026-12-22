// The faults of a slide as a person would count them: a piece that runs into many others is one fault, said once with
// how many it meets; and a move that would only set a piece on another one, or off the slide, is not offered.
import type { Box, Emu } from "@agentic-office/types";
import { intersect, isBackground } from "@agentic-office/service/core/fit";
import type { DrawnDeck } from "../deck/drawn.ts";
import { pairOf } from "../deck/overlaps.ts";
import type { StillFault } from "../still-faults.ts";
import { leaves, type Slide } from "./drawn-slide.ts";

/** Pieces that one other meets, from which on they are one fault of that one. */
const MANY = 3;
/** Pieces that meet by less than this, 0.03 in, are not seen to. */
const TOUCH = 27_432;
const EMU = 914_400;

const MOVE = /write `([xy]) (-?[\d.]+)` for `[xy] (-?[\d.]+)`/u;
const ELSEWHERE = "move one of the two clear of the other, or make it smaller";

const ownOf = (f: StillFault): string => f.key.split(">")[0] ?? "";
const meet = (a: Box, b: Box): boolean => {
  const i = intersect(a, b);
  return i !== null && i.w > TOUCH && i.h > TOUCH;
};

/** Whether a piece moved by so much stands on none it is clear of now, and on the slide. */
function landsClear(d: DrawnDeck, s: Slide, own: string, by: { readonly x: number; readonly y: number }): boolean {
  const path = s.at.get(own);
  if (path === undefined) return true;
  const { cx, cy } = d.deck.size;
  const ours = leaves(s.fit, path);
  const others = leaves(s.fit, []).filter((o) => !ours.some((q) => q.model === o.model) && !isBackground(o.extent, { cx, cy }));
  return ours.every(({ extent: { extent } }) => {
    if (extent === null) return true;
    const to: Box = { ...extent, x: (extent.x + by.x) as Emu, y: (extent.y + by.y) as Emu };
    const on = to.x >= 0 && to.y >= 0 && to.x + to.w <= cx && to.y + to.h <= cy;
    return on && others.every(({ extent: o }) => o.extent === null || !meet(to, o.extent) || meet(extent, o.extent));
  });
}

/** The fault with the move it offers, where that sets its piece clear; else with what else to do. */
function withMove(d: DrawnDeck, s: Slide | null, f: StillFault): StillFault {
  const [, axis, to, was] = MOVE.exec(f.fix) ?? [];
  if (s === null || axis === undefined) return f;
  const by = Math.round((Number(to) - Number(was)) * EMU);
  return landsClear(d, s, ownOf(f), { x: axis === "x" ? by : 0, y: axis === "y" ? by : 0 }) ? f : { ...f, fix: ELSEWHERE };
}

const placeOf = (f: StillFault): string => /^slide \d+/u.exec(f.at)?.[0] ?? f.at;

/** The faults of one piece with many others as one of that piece. */
function gathered(s: Slide | null, own: string, fs: readonly StillFault[]): StillFault {
  const others = fs.map((f) => (pairOf(f.key)?.of ?? "").split(" ").find((a) => a !== own) ?? "");
  const [a = "", b = ""] = others;
  const path = s?.at.get(own);
  const worded = s === null || path === undefined || leaves(s.fit, path).some((p) => p.extent.words.length > 0);
  return {
    key: `${own}>many`,
    at: `${fs[0] === undefined ? "" : placeOf(fs[0])}, {${own}}`,
    seen: `it runs into ${others.length} other pieces: {${a}}, {${b}} and ${others.length - 2} more`,
    fix: worded ? "write fewer words in it or make them smaller until it clears them, or move it where nothing stands" : "make it smaller until it clears them, or move it where nothing stands",
    rank: 1,
    named: true,
  };
}

/** The faults of one slide, those of a piece that meets many others once, the piece that meets most first. */
function onePerPiece(s: Slide | null, fs: readonly StillFault[]): StillFault[] {
  const met = new Map<string, StillFault[]>();
  for (const f of fs) for (const a of (pairOf(f.key)?.of ?? "").split(" ").filter((x) => x !== "")) met.set(a, [...(met.get(a) ?? []), f]);
  const [most] = [...met].toSorted(([, a], [, b]) => b.length - a.length);
  if (most === undefined || most[1].length < MANY) return [...fs];
  const [own, its] = most;
  return [gathered(s, own, its), ...onePerPiece(s, fs.filter((f) => !its.includes(f)))];
}

/** A deck's faults, each cause once and each move one that clears it. `slideAt`: a slide by its number. */
export function toldOnce(d: DrawnDeck, slideAt: (n: number) => Slide | null, faults: readonly StillFault[]): StillFault[] {
  return [...Map.groupBy(faults, placeOf)].flatMap(([place, fs]) => {
    const s = slideAt(Number(/^slide (\d+)/u.exec(place)?.[1] ?? 0));
    return onePerPiece(s, fs).map((f) => withMove(d, s, f));
  });
}
