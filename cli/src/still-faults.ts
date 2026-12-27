// The faults the saves of a session left in a file, kept in its folder's state: each check of a save that names a fault
// a person would send the file back for puts it here, with its place, what that person sees and the line that puts it
// right. ao pending hands them over before a turn ends and ao close before it closes (hand-over.ts), each once while it
// stands. The record speaks of one version of the file, the one the save wrote: of a file changed since, by an undo or
// outside ao, it says nothing. Nothing depends on it, so one that does not read counts as none.
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import type { Schema } from "@agentic-office/tools";
import { sessionId } from "./sessions.ts";

/** Where a later save's checks look whether a fault it did not touch still stands, in a format whose checks see a save's own cells alone. */
export interface Watch {
  readonly kind: string;
  readonly sheet: string;
  /** The cells it is in, or the formulas that make it. */
  readonly cells: readonly string[];
  /** What stands there while the fault does: an error's cause, the formulas, a chart's title. */
  readonly found: string;
}

export interface StillFault {
  /** Stays while the fault does. */
  readonly key: string;
  /** Its place and the words there: `slide 2, title "The harvest…"`. */
  readonly at: string;
  /** What a person who opens the file sees, as the rest of a sentence that starts with the place. */
  readonly seen: string;
  /** What to write to put it right, as a sentence without its stop. */
  readonly fix: string;
  /** The worst first: 1 for what cannot be read, or reads wrong, up to 3 for what looks unfinished. */
  readonly rank: number;
  /** Whether a receipt named it. */
  readonly named: boolean;
  /** Its line in the receipt of the save that found it. */
  readonly line?: string | undefined;
  readonly watch?: Watch | undefined;
  /** Of a total that does not work out, as of a finding of ao check: its figures, and what it says beside what its rows come to. */
  readonly figures?: readonly string[] | undefined;
  readonly apart?: readonly [says: string, comes: string] | undefined;
}

const WatchSchema = z.strictObject({ kind: z.string(), sheet: z.string(), cells: z.array(z.string()), found: z.string() });
const FaultSchema: Schema<StillFault> = z.strictObject({
  key: z.string(),
  at: z.string(),
  seen: z.string(),
  fix: z.string(),
  rank: z.number(),
  named: z.boolean(),
  line: z.optional(z.string()),
  watch: z.optional(WatchSchema),
  figures: z.optional(z.array(z.string())),
  apart: z.optional(z.tuple([z.string(), z.string()])),
});
const RecordSchema = z.strictObject({
  version: z.string(),
  /** Each fault with the session whose save first left it, null for a command of no session. */
  faults: z.array(z.strictObject({ by: z.nullable(z.string()), fault: FaultSchema })),
  /** The keys of those handed over. */
  handed: z.array(z.string()),
});
type Kept = z.infer<typeof RecordSchema>;

const recordIn = (p: Paths): string => join(p.state, "still-faults.json");

function keptOf(p: Paths): Kept | null {
  try {
    return readJson(recordIn(p), RecordSchema);
  } catch {
    return null;
  }
}

/** The faults the saves before found, for a check that looks at each again. */
export const faultsIn = (p: Paths): StillFault[] => (keptOf(p)?.faults ?? []).map((f) => f.fault);

/** The faults a save's checks find in the file it wrote, in place of those the save before found. */
export function keepFaults(p: Paths, faults: readonly StillFault[], env: NodeJS.ProcessEnv): void {
  const was = keptOf(p);
  if (faults.length === 0 && was === null) return;
  const session = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  const by = new Map((was?.faults ?? []).map((f) => [f.fault.key, f.by] as const));
  const keys = new Set(faults.map((f) => f.key));
  writeJson(recordIn(p), {
    version: versionAt(p.file),
    faults: faults.map((fault) => ({ by: by.has(fault.key) ? (by.get(fault.key) ?? null) : session, fault })),
    handed: (was?.handed ?? []).filter((k) => keys.has(k)),
  });
}

/** The faults `session` left in the file as it is and that were not handed over yet, the worst first; from now on they are. */
export function faultsDue(p: Paths, session: string | null): StillFault[] {
  const kept = keptOf(p);
  if (kept === null) return [];
  const handed = new Set(kept.handed);
  const due = kept.faults.flatMap((f) => (f.by === session && !handed.has(f.fault.key) ? [f.fault] : []));
  if (due.length === 0 || versionAt(p.file) !== kept.version) return [];
  writeJson(recordIn(p), { ...kept, handed: [...kept.handed, ...due.map((f) => f.key)] });
  return due.sort((a, b) => a.rank - b.rank);
}
