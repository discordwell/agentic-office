// How a turn closes. "built": the tool states what changed, from the drafts, and
// the model states only what it did not do, what it could not verify, and the few assertions only its intent can make,
// which are the one thing still checked. DocPolicy.closing picks one.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "./schemas.ts";
import type { FinishInputWithWrites } from "./tools/arm-inputs.ts";
import {
  ClaimedGapSchema,
  ClaimedQuestionSchema,
  type ClaimedGap,
  type ClaimedQuestion,
  type FinishInput,
} from "./tools/inputs.ts";

export type ClosingMode = "built" | "stated";
export const CLOSING_MODES: readonly ClosingMode[] = ["stated", "built"];
/** An arm file's [domain.turn] table: `closing`. Left out, the arm's kind decides. */
interface TurnTable {
  readonly closing?: ClosingMode;
}
export const TurnTableSchema: Schema<TurnTable> = z.strictObject({
  closing: opt(z.enum(["stated", "built"])),
});

/** What only the model's intent can state: "I moved X", "I deleted X" (now ""), "X now reads...". */
interface ClaimedAssertion {
  readonly doc?: string;
  /** Absent: the one block the turn changed whose text holds `now`. */
  readonly anchor?: string;
  readonly now: string;
  readonly summary?: string;
}
/**
 * The built closing call as the model is told it: no list, since the record is
 * the tool's. What the request asked and the turn did not do, what no result confirmed, and a note.
 */
interface FinishInputBuilt {
  readonly outcome: FinishInput["outcome"];
  readonly notDone?: readonly ClaimedGap[];
  readonly unverified?: readonly string[];
  readonly note?: string;
  readonly why?: string;
  readonly question?: ClaimedQuestion;
  readonly text?: string;
}
/** What the kernel reads: a list sent from habit (`assert`, `changes`), in any shape, is counted, never refused. */
export interface FinishInputBuiltWire extends FinishInputBuilt {
  readonly assert?: readonly unknown[];
  readonly changes?: readonly unknown[];
}

const ClaimedAssertionSchema: Schema<ClaimedAssertion> = z.strictObject({
  doc: opt(z.string()),
  anchor: opt(z.string()),
  now: z.string(),
  summary: opt(z.string()),
});
const outcome = z.enum(["edited", "no_change", "asked", "declined"]);
export const FinishInputBuiltSchema: Schema<FinishInputBuilt> = z.strictObject({
  outcome,
  notDone: opt(z.array(ClaimedGapSchema)),
  unverified: opt(z.array(z.string())),
  note: opt(z.string()),
  why: opt(z.string()),
  question: opt(ClaimedQuestionSchema),
  text: opt(z.string()),
});
export const FinishInputBuiltWireSchema: Schema<FinishInputBuiltWire> = z.strictObject({
  outcome,
  notDone: opt(z.array(ClaimedGapSchema)),
  unverified: opt(z.array(z.string())),
  note: opt(z.string()),
  assert: opt(z.array(z.unknown())),
  changes: opt(z.array(z.unknown())),
  why: opt(z.string()),
  question: opt(ClaimedQuestionSchema),
  text: opt(z.string()),
});

/**
 * A built closing call in the stated claim's shape, which the claims check judges: its assertions as the claimed
 * changes of an edited claim, and its note apart. `text` on an edited or no_change call is its note, not a refusal.
 * `outcome`: the one the model sent, for the record; the claim judged is "edited" whenever it asserts anything.
 */
export function builtClaim(input: FinishInputBuiltWire): {
  readonly claim: FinishInputWithWrites;
  readonly note: string | null;
  readonly asserted: number;
} {
  const { assert, changes, note, text, ...rest } = input;
  // An item read as an assertion: one in the assertion's shape; any other is counted as sent and compared with nothing.
  const sent = [...(assert ?? []), ...(changes ?? [])];
  const asserted = sent.flatMap((a) => {
    const r = z.safeParse(ClaimedAssertionSchema, a);
    return r.success ? [{ ...r.data, summary: r.data.summary ?? "" }] : [];
  });
  const noted = rest.outcome === "edited" || rest.outcome === "no_change";
  const said = [note, noted ? text : undefined].filter((t): t is string => t !== undefined);
  // asked and declined take no unverified in the stated claim; the record keeps it all the same.
  const { unverified: _kept, ...plain } = rest;
  const base = noted ? rest : { ...plain, ...(text === undefined ? {} : { text }) };
  const claim: FinishInputWithWrites =
    asserted.length > 0
      ? {
          outcome: "edited",
          changes: asserted,
          ...(rest.notDone === undefined ? {} : { notDone: rest.notDone }),
          ...(rest.unverified === undefined ? {} : { unverified: rest.unverified }),
        }
      : rest.outcome === "edited"
        ? { ...base, changes: [] }
        : base;
  return { claim, note: said.length === 0 ? null : said.join(" "), asserted: sent.length };
}

/** A target that differs from its base, as FormatCore.netChanges gives it. `what`: the change in a person's words. */
export interface NetChange {
  readonly anchor: string;
  readonly now: string | null;
  readonly what?: string;
  /** The record's words of the target now, around the change; absent: `now` from its start. */
  readonly excerpt?: string;
}
/** One target a draft changed, as the tool read it: the same list the claim the drafts support is built from. */
export interface BuiltChange {
  readonly doc: string;
  readonly anchor: string;
  /** null: gone. */
  readonly now: string | null;
  /** The change in a person's words, where the format gives one ("moved from slide 2 to slide 5"). */
  readonly what: string | null;
  /** Its words now around the change, where the format gives them; null: `now` from its start. */
  readonly excerpt: string | null;
}
/** The statement of record a built closing call answers with, beside the turn statement once the turn closed. */
export interface BuiltRecord {
  readonly changes: readonly BuiltChange[];
  /** What the tools know was not done: refused calls still open, displaced operations, calls with no answer. */
  readonly toolNotDone: readonly ClaimedGap[];
  /** What the tools know is not verified: a format's layout defects, new errors, values not computed. */
  readonly toolUnverified: readonly string[];
  readonly notDone: readonly ClaimedGap[];
  readonly unverified: readonly string[];
  readonly note: string | null;
  /** The outcome the model sent; the statement's outcome is the tool's. */
  readonly sent: FinishInput["outcome"];
  readonly asserted: number;
  /** The listed items the record disagrees with: counted for findings and said in one line, never a refusal. */
  readonly failed: number;
  /** What changed with the changes and is none of its own, in a person's words: a list item renumbered. */
  readonly also: readonly string[];
}

const BuiltChangeSchema: Schema<BuiltChange> = z.strictObject({
  doc: z.string(),
  anchor: z.string(),
  now: z.nullable(z.string()),
  what: z.nullable(z.string()),
  excerpt: z.nullable(z.string()),
});
export const BuiltRecordSchema: Schema<BuiltRecord> = z.strictObject({
  changes: z.array(BuiltChangeSchema),
  toolNotDone: z.array(ClaimedGapSchema),
  toolUnverified: z.array(z.string()),
  notDone: z.array(ClaimedGapSchema),
  unverified: z.array(z.string()),
  note: z.nullable(z.string()),
  sent: z.enum(["edited", "no_change", "asked", "declined"]),
  asserted: z.number().int().min(0),
  failed: z.number().int().min(0),
  also: z.array(z.string()),
});
