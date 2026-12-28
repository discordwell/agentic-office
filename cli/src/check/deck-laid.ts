// A deck laid out as its slides show it, with no folder beside it: the faults of ao's own saves (words past their box,
// one piece over another, a gap where a placeholder was left empty) are found in a layout, and a file that something
// else wrote has none. Both files are laid out in one private folder of their own, gone with the check.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { copyFolder } from "@agentic-office/host/copy-folder";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import { keepOpened, standingIn } from "../deck/faults.ts";
import type { DeckBase, Layout } from "@agentic-office/deck/folder";
import { faultLines } from "../deck/last-lines.ts";
import { laidOut } from "../deck/on-disk.ts";
import { deckLeft } from "../deck/left-faults.ts";
import { pairOf } from "@agentic-office/deck/overlaps";
import { keptAnew } from "../deck/opened-again.ts";
import { aoPorts } from "../ports.ts";
import type { StillFault } from "@agentic-office/service/ao/found";
import { meantIn } from "@agentic-office/deck/found/deck-meant";
import { ownOf, toldOnce } from "./deck-once.ts";
import { slidesOf, type Slide } from "@agentic-office/deck/found/drawn-slide";

export interface DeckLaid {
  /** The deck as it was; null where none is known. */
  readonly was: DeckBase | null;
  readonly now: DeckBase;
  /** The faults the deck shows now and did not show then. */
  readonly faults: readonly StillFault[];
  /** The slides as they are drawn, each piece's own box and its letters'; null of a file whose model does not read. */
  readonly drawn: { readonly was: DrawnDeck | null; readonly now: DrawnDeck | null };
}

/** An overlap or overrun under this many inches shows in no slide, but where it is half a line of small print. */
const SEEN = 0.12;
const EMU = 914_400;
/**
 * Faults found in the file itself: an arrow left loose (ao/check/deck.ts), told here from what it joined before by
 * anchors that a file read anew has not, and words in the colour behind them (deck-unseen.ts).
 */
const ELSEWHERE = />(?:ends in nothing|off its arrow|aslant|out of line by a hair|words unseen)$/u;

/** How far a fault reaches, in inches: the shorter side of an overlap, else how far it runs; null for one without a size. */
function reachOf(f: StillFault): number | null {
  const [, w = "", h = ""] = /([\d.]+) × ([\d.]+) in of it/u.exec(f.seen) ?? [];
  if (w !== "") return Math.min(Number(w), Number(h));
  const by = / run(?:s)? ([\d.]+) in past /u.exec(f.seen)?.[1];
  return by === undefined ? null : Number(by);
}

const quotedIn = (t: string): string[] => [...t.matchAll(/"([^"]+)"/gu)].map((m) => m[1] ?? "");
const wordsOf = (f: StillFault): string[] => [...quotedIn(f.at), ...quotedIn(f.seen)];

/** Places nearer than this, 0.1 in, are one: a program that saves a deck again writes sizes of its own. */
const NEAR = 91_440;

/** The letters of a word broken over two lines; 0 for another fault. */
const brokenIn = (f: StillFault): number => /^its word "([^"]+)" is broken over two lines$/u.exec(f.seen)?.[1]?.length ?? 0;

/** Where the two pieces stand that a fault is between, or the one that breaks a word; null for another fault of one piece alone. */
function spotOf(f: StillFault, s: Slide | null): readonly number[] | null {
  const of = brokenIn(f) > 0 ? [ownOf(f)] : (pairOf(f.key)?.of ?? "").split(" ");
  const pieces = of.flatMap((a) => s?.fit.all.find(([, path]) => path === s.at.get(a))?.[2]?.box ?? []);
  return pieces.length < of.length || (of.length < 2 && brokenIn(f) === 0) ? null : pieces.flatMap((b) => [b.x, b.y, b.w, b.h]).toSorted((a, b) => a - b);
}

/** The number of the slide a fault is on; 0 for the slide master. */
const numberOf = (f: StillFault): number => Number(/^slide (\d+)/u.exec(f.at)?.[1] ?? 0);

/** The one or two pieces that a fault is of, by their anchors. */
const piecesOf = (f: StillFault): string => pairOf(f.key)?.of ?? ownOf(f);

/** A fault with the place of its pieces, and whether each of them stands in the other deck too. */
interface Spotted {
  readonly fault: StillFault;
  readonly spot: readonly number[] | null;
  readonly inBoth: boolean;
}
const spotted = (faults: readonly StillFault[], slideAt: (n: number) => Slide | null, other: ReadonlySet<string>): Spotted[] =>
  faults.map((fault) => ({ fault, spot: spotOf(fault, slideAt(numberOf(fault))), inBoth: piecesOf(fault).split(" ").every((a) => other.has(a)) }));

/** Whether a fault on the same words, or in the same places, reached as far in the deck as it was: a slide's number in a
 *  box too narrow for its two digits is broken there whatever it counts. Else neither is a sign where both faults are of
 *  pieces that stood then and stand now: of two tables under one heading, the fault of one is not the other's. One that
 *  has no size, as an arrow's through a word, may have stood there by a hair, untold. */
const stood = ({ fault: f, spot, inBoth }: Spotted, had: readonly Spotted[]): boolean => {
  const [words, reach, broken] = [new Set(wordsOf(f)), reachOf(f), brokenIn(f)];
  const isOfOthers = (o: Spotted): boolean => (reach !== null || broken > 0) && inBoth && o.inBoth && piecesOf(o.fault) !== piecesOf(f);
  const isThere = (o: Spotted): boolean => spot?.length === o.spot?.length && broken <= brokenIn(o.fault) && spot?.every((v, i) => Math.abs(v - (o.spot?.[i] ?? 0)) < NEAR) === true;
  const same = (o: Spotted): boolean => (isOfOthers(o) ? broken > 0 && isThere(o) : wordsOf(o.fault).some((w) => words.has(w)) || isThere(o));
  return had.some((o) => same(o) && (reach === null || (reachOf(o.fault) ?? reach) + SEEN > reach));
};
/** Whether a viewer sees the fault on its slide: half a line of the piece's own words is enough, as it cuts them through. */
function shows(f: StillFault, s: Slide | null): boolean {
  if (ELSEWHERE.test(f.key)) return false;
  const reach = reachOf(f);
  if (reach === null || reach >= SEEN) return true;
  const lines = s?.fit.all.find(([, path]) => path === s.at.get(ownOf(f)))?.[2]?.words ?? [];
  return lines.length > 0 && reach * EMU >= Math.min(...lines.map((l) => l.h)) / 2;
}

const NOTHING = { slides: [], files: {}, quiet: {} } as const;

type SlideBy = (anchor: string) => Slide | null;

/** A laid-out deck's slides as they are drawn, by anchor and by number, and all their pieces; none of a file whose model does not read. */
function drawnSlides({ base, drawn }: Layout): { readonly by: SlideBy; readonly at: (n: number) => Slide | null; readonly pieces: () => ReadonlySet<string> } {
  const by = drawn === undefined ? () => null : slidesOf(drawn, base.slides.map((s) => s.anchor));
  return { by, at: (n) => by(base.slides.find((s) => s.number === n)?.anchor ?? ""), pieces: () => new Set(base.slides.flatMap((s) => [...(by(s.anchor)?.at.keys() ?? [])])) };
}

/** The faults of a laid-out deck that `before` had not, as a save hands them over, less what its slides were meant to show. */
function leftIn(p: Paths, before: DeckBase, { base, drawn }: Layout, slideAt: SlideBy, wasAt: SlideBy = () => null): StillFault[] {
  const standing = standingIn(p, before, base);
  const meant = drawn === undefined ? null : meantIn(drawn, slideAt, wasAt);
  const slideOf = (f: StillFault): Slide | null => slideAt(base.slides.find((s) => s.number === numberOf(f))?.anchor ?? "");
  return deckLeft(faultLines(standing.filter((f) => meant?.(f) !== true)), base).filter((f) => shows(f, slideOf(f)));
}

export async function deckLaid(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv): Promise<DeckLaid> {
  const dir = copyFolder("ao-check-");
  const ports = aoPorts(env);
  try {
    const p = pathsOf(join(dir, "deck.pptx"));
    const host = newHost();
    const laid = (file: Uint8Array): Promise<Layout> => {
      writeFileSync(p.file, file);
      return laidOut(p, host, ports);
    };
    const was = old === null ? null : await laid(old);
    if (was !== null) keepOpened(p, was.base, was.overs, was.own);
    const shown = await laid(bytes);
    const now = shown.base;
    if (was !== null) keptAnew(p, was.base, now);
    const slides = drawnSlides(shown);
    const before = was === null ? null : drawnSlides(was);
    const left = leftIn(p, was?.base ?? { ...now, ...NOTHING }, shown, slides.by, before?.by);
    const had = was === null || before === null || left.length === 0 ? [] : spotted(leftIn(pathsOf(join(dir, "alone.pptx")), { ...was.base, ...NOTHING }, was, before.by), before.at, slides.pieces());
    const anew = spotted(left, slides.at, had.length === 0 ? new Set() : (before?.pieces() ?? new Set())).filter((f) => !stood(f, had)).map((f) => f.fault);
    const faults = shown.drawn === undefined ? anew : toldOnce(shown.drawn, slides.at, anew);
    return { was: was?.base ?? null, now, faults, drawn: { was: was?.drawn ?? null, now: shown.drawn ?? null } };
  } finally {
    await ports.close();
    rmSync(dir, { recursive: true, force: true });
  }
}
