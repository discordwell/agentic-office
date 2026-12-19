// The side store's rows in a file of the state folder: the whole state, the open turn's proposals and journal
// included, written before each call returns.
import {
  AnchorMapSchema,
  DraftRevSchema,
  JournalEntrySchema,
  ProposalIdSchema,
  TurnStatementSchema,
  TurnTerminalSchema,
  VersionIdSchema,
} from "@agentic-office/contracts";
import { SideStore, type SideHeld, type SideRows } from "@agentic-office/runtime/ao";
import { TurnIdSchema } from "@agentic-office/tools";
import { z } from "zod";
import { keepAnchors, keptAnchors } from "./kept-anchors.ts";
import { readJson, writeAtomic, type Paths } from "./state.ts";

const HeldSchema = z.strictObject({
  schema: z.literal(1),
  carried: z.record(
    z.string(),
    z.strictObject({ draft: DraftRevSchema, version: VersionIdSchema }),
  ),
  anchors: z.record(z.string(), AnchorMapSchema),
  stamps: z.record(z.string(), z.array(z.string())),
  next: z.number().int().min(1),
  proposals: z.array(
    z.strictObject({
      proposal: ProposalIdSchema,
      turn: TurnIdSchema,
      journal: z.array(JournalEntrySchema),
    }),
  ),
  closed: z.nullable(
    z.strictObject({
      turn: TurnIdSchema,
      terminal: TurnTerminalSchema,
      statement: TurnStatementSchema,
    }),
  ),
});

/** The state in `.state/sidecar.json`. A deck's anchors are also kept outside the folder (kept-anchors.ts). */
export function diskRows(p: Paths): SideRows {
  const decks = /\.pptx$/iu.test(p.file);
  return {
    load() {
      const read = readJson(p.sidecar, HeldSchema);
      const held: SideHeld | null =
        read === null
          ? null
          : {
              carried: read.carried,
              anchors: read.anchors,
              stamps: read.stamps,
              proposals: [],
              closed: read.closed,
              next: read.next,
            };
      return Promise.resolve(held);
    },
    save(held) {
      writeAtomic(p.sidecar, `${JSON.stringify({ schema: 1, ...held })}\n`);
      return Promise.resolve();
    },
    ...(decks ? { keptAnchors, keepAnchors } : {}),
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
export function dateNow(env: NodeJS.ProcessEnv = process.env): string {
  return `${(sourceDate(env) ?? new Date()).toISOString().slice(0, 19)}Z`;
}

export class DiskSidecarStore extends SideStore {
  constructor(p: Paths) {
    super(diskRows(p), sourceDate(process.env));
  }
}
