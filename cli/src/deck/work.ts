// A deck as its session was first given it and as it stands after a save, for the checks of the whole work: what is left
// of the old deck (left-of-old.ts) and what is missing of the document it is made from (missing-points.ts).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { seedOf } from "../look.ts";
import type { StillFault } from "@agentic-office/service/ao/found";
import { deckSaid, DeckSaidSchema, type DeckSaid } from "./deck-said.ts";
import type { DeckBase } from "@agentic-office/deck/folder";
import { readBase } from "./on-disk.ts";
import { leftOfOld, writtenOver } from "./left-of-old.ts";
import { missingPoints } from "./missing-points.ts";
import { drawnLeft } from "./old-drawn.ts";

export interface Work {
  readonly p: Paths;
  /** The file as the session was first given it. */
  readonly given: Uint8Array;
  readonly old: DeckSaid;
  readonly now: DeckSaid;
  /** The folder as the save left it, for the lines that hold what is named. */
  readonly base: DeckBase;
}

/** The old deck as the session was first given it, read once and kept in the folder's state. */
function oldOf(p: Paths, bytes: Uint8Array): DeckSaid | null {
  const path = join(p.state, "deck-given.json");
  const kept = readJson(path, DeckSaidSchema);
  if (kept !== null) return kept;
  const said = deckSaid(bytes);
  if (said !== null) writeJson(path, said);
  return said;
}

function workOf(p: Paths): Work | null {
  const [seed, base] = [seedOf(p), readBase(p)];
  if (seed === null || base === null) return null;
  const bytes = new Uint8Array(readFileSync(p.file));
  if (Buffer.from(seed.bytes).equals(bytes)) return null;
  const [old, now] = [oldOf(p, seed.bytes), deckSaid(bytes)];
  return old === null || now === null ? null : { p, given: seed.bytes, old, now, base };
}

/** What the whole work still asks after a save. */
export interface WorkLeft {
  /** For the hand-over (still-faults.ts). */
  readonly faults: readonly StillFault[];
  /** For the save's receipt. */
  readonly lines: readonly string[];
  /** Whether something is left of an old deck this one was written over, which names every old word by itself. */
  readonly over: boolean;
}

export function workLeft(p: Paths, env: NodeJS.ProcessEnv): WorkLeft {
  const w = workOf(p);
  if (w === null) return { faults: [], lines: [], over: false };
  const left = leftOfOld(w, env);
  return {
    faults: [...(left ?? []), ...drawnLeft(w), ...missingPoints(w, env)],
    lines: left === null ? [] : writtenOver(w),
    over: (left?.length ?? 0) > 0,
  };
}
