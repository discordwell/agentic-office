// The side store's rows in a file of the state folder: what a command reads of the ones before it, written before each
// call returns. A turn's own record, its proposals, their journal and the closed turn's statement, holds the document's
// text and every figure a receipt says, and no later command reads it: it stays in the command, so nothing in it can
// make a state the next command cannot read.
import { AnchorMapSchema, DraftRevSchema, VersionIdSchema } from "@agentic-office/contracts";
import { keptOf, SideStore, type SideRows } from "@agentic-office/runtime/ao";
import { z } from "zod";
import { keepAnchors, keptAnchors, lastKept } from "./kept-anchors.ts";
import { readJson, writeJson, type Paths } from "./state.ts";

const HeldSchema = z.strictObject({
  schema: z.literal(1),
  carried: z.record(
    z.string(),
    z.strictObject({ draft: DraftRevSchema, version: VersionIdSchema }),
  ),
  anchors: z.record(z.string(), AnchorMapSchema),
  stamps: z.record(z.string(), z.array(z.string())),
  next: z.number().int().min(1),
  /** An older ao's record of its turn, whatever it holds; none of this one's, in the form that ao reads. */
  proposals: z.unknown(),
  closed: z.unknown(),
});

/** The state in `.state/sidecar.json`. The anchors are also kept outside the folder (kept-anchors.ts). */
export function diskRows(p: Paths): SideRows {
  return {
    load() {
      const read = readJson(p.sidecar, HeldSchema);
      if (read === null) return Promise.resolve(null);
      const { carried, anchors, stamps, next } = read;
      return Promise.resolve({ carried, anchors, stamps, next, proposals: [], closed: null });
    },
    save(held) {
      writeJson(p.sidecar, { schema: 1, ...keptOf(held), proposals: [], closed: null });
      return Promise.resolve();
    },
    keptAnchors,
    keepAnchors: (version, map) => keepAnchors(version, map, p.file),
    lastKept: () => lastKept(p.file),
  };
}

/**
 * The date SOURCE_DATE_EPOCH gives, whole seconds since 1970 as reproducible builds set it, which every tracked change,
 * comment and note a save writes takes; null, and the clock's, when it is unset or not a whole number of seconds.
 */
function sourceDate(env: NodeJS.ProcessEnv): Date | null {
  const s = env["SOURCE_DATE_EPOCH"] ?? "";
  const d = /^\d+$/u.test(s) ? new Date(Number(s) * 1000) : null;
  return d === null || Number.isNaN(d.getTime()) ? null : d;
}

/** w:date to the second, as Word writes it, of now: SOURCE_DATE_EPOCH's date when it is set, else the clock's. */
export function dateNow(): string {
  return `${(sourceDate(process.env) ?? new Date()).toISOString().slice(0, 19)}Z`;
}

export class DiskSidecarStore extends SideStore {
  constructor(p: Paths) {
    super(diskRows(p), sourceDate(process.env));
  }
}
