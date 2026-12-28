// The faults of a slide as a person would count them: a piece that runs into many others is one fault, said once with
// how many it meets; and a move that would only set a piece on another one, or off the slide, is not offered.
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import { pairOf } from "@agentic-office/deck/overlaps";
import type { StillFault } from "@agentic-office/service/ao/found";
import { aboveInk } from "./deck-above-ink.ts";
import { apart, ELSEWHERE } from "./deck-apart.ts";
import { flatBox } from "./deck-flat-box.ts";
import { landsClear, runsPerhaps, runsUnseen } from "@agentic-office/deck/found/deck-lands";
import { boxHolds, pastBand } from "./deck-past-band.ts";
import { pastEdge } from "./deck-past-edge.ts";
import { isSetOn } from "@agentic-office/deck/found/deck-set-on";
import { leaves, type Slide } from "@agentic-office/deck/found/drawn-slide";

/** Pieces that one other meets, from which on they are one fault of that one. */
const MANY = 3;
const EMU = 914_400;

const MOVE = /write `([xy]) (-?[\d.]+)` for `[xy] (-?[\d.]+)`/u;

/** Words past their own box, as left-faults.ts says it. */
const OVERFLOWS = /^its words run [\d.]+ in past their box$/u;

/** The piece that a fault is of, by its anchor. */
export const ownOf = (f: StillFault): string => f.key.split(">")[0] ?? "";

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
    fix: `move it where nothing stands, or ${worded ? "set its text smaller" : "make it smaller"}`,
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
    const flat = [...new Map(fs.flatMap((f) => flatBox(s, f) ?? []).map((f) => [ownOf(f), f] as const)).values()];
    const isFlat = (f: StillFault): boolean => flat.some((x) => (pairOf(f.key)?.of.split(" ") ?? [ownOf(f)]).includes(ownOf(x)));
    const seen = fs.filter((f) => !isFlat(f) && (s === null || (!isSetOn(d, s, f) && (OVERFLOWS.test(f.seen) ? !runsUnseen(d, s, ownOf(f)) && !runsPerhaps(d, s, ownOf(f)) : !boxHolds(s, f, fs)))));
    return [...flat, ...onePerPiece(s, seen).map((f) => pastBand(d, s, pastEdge(d, s, aboveInk(d, s, apart(d, s, withMove(d, s, f))))))];
  });
}
