// A deck laid out as its slides show it, with no folder beside it: the faults of ao's own saves (words past their box,
// one piece over another, a gap where a placeholder was left empty) are found in a layout, and a file that something
// else wrote has none. Both files are laid out in one private folder of their own, gone with the check.
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { keepOpened, standingIn } from "../deck/faults.ts";
import type { DeckBase, Layout } from "../deck/folder.ts";
import { faultLines } from "../deck/last-lines.ts";
import { laidOut } from "../deck/laid-out.ts";
import { deckLeft } from "../deck/left-faults.ts";
import { keptAnew } from "../deck/opened-again.ts";
import { aoPorts } from "../ports.ts";
import type { StillFault } from "../still-faults.ts";

export interface DeckLaid {
  /** The deck as it was; null where none is known. */
  readonly was: DeckBase | null;
  readonly now: DeckBase;
  /** The faults the deck shows now and did not show then. */
  readonly faults: readonly StillFault[];
}

/** An overlap or overrun under this many inches shows in no slide. */
const SEEN = 0.12;
/**
 * Faults told from what an arrow joined before, by anchors that a file read anew has not: an arrow left loose is found
 * in the file itself (ao/check/deck.ts).
 */
const BY_ANCHOR = />(?:ends in nothing|off its arrow|aslant|out of line by a hair)$/u;

/** How far a fault reaches, in inches: the shorter side of an overlap, else how far it runs; null for one without a size. */
function reachOf(f: StillFault): number | null {
  const [, w = "", h = ""] = /([\d.]+) × ([\d.]+) in of it/u.exec(f.seen) ?? [];
  if (w !== "") return Math.min(Number(w), Number(h));
  const by = / run(?:s)? ([\d.]+) in past /u.exec(f.seen)?.[1] ?? /([\d.]+) in less high/u.exec(f.fix)?.[1];
  return by === undefined ? null : Number(by);
}

const quotedIn = (t: string): string[] => [...t.matchAll(/"([^"]+)"/gu)].map((m) => m[1] ?? "");
const wordsOf = (f: StillFault): string[] => [...quotedIn(f.at), ...quotedIn(f.seen)];

/** Whether a fault on the same words reached as far in the deck as it was: a program that saves a deck again writes sizes of its own. */
const stood = (f: StillFault, had: readonly StillFault[]): boolean => {
  const [words, reach] = [new Set(wordsOf(f)), reachOf(f)];
  return had.some((o) => wordsOf(o).some((w) => words.has(w)) && (reach === null || (reachOf(o) ?? reach) + SEEN > reach));
};
const shows = (f: StillFault): boolean => !BY_ANCHOR.test(f.key) && (reachOf(f) ?? SEEN) >= SEEN;

const NOTHING = { slides: [], files: {}, quiet: {} } as const;

/** The faults of a laid-out deck that `before` had not, as a save hands them over. */
const leftIn = (p: Paths, before: DeckBase, now: DeckBase): StillFault[] => deckLeft(faultLines(standingIn(p, before, now)), now);

export async function deckLaid(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv): Promise<DeckLaid> {
  const dir = mkdtempSync(join(tmpdir(), "ao-check-"));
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
    const { base: now } = await laid(bytes);
    if (was !== null) keptAnew(p, was.base, now);
    const left = leftIn(p, was?.base ?? { ...now, ...NOTHING }, now).filter(shows);
    if (was === null || left.length === 0) return { was: was?.base ?? null, now, faults: left };
    const had = leftIn(pathsOf(join(dir, "alone.pptx")), { ...was.base, ...NOTHING }, was.base);
    return { was: was.base, now, faults: left.filter((f) => !stood(f, had)) };
  } finally {
    await ports.close();
    rmSync(dir, { recursive: true, force: true });
  }
}
