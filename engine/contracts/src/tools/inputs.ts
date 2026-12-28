// The wire schemas of Word's reads and of the tools every format shares. Each is one flat object at the root with no
// root combinator. Unknown fields are refused here; the session repairs near misses before it parses (ReceiptNote).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { StoryScope } from "@agentic-office/types";
import { opt, StoryScopeSchema } from "../schemas.ts";

/** `doc` is the file name or the file id. With one document in the session it may be left out. */
export interface OutlineInput {
  readonly doc?: string;
  /** Heading levels listed, default 2. */
  readonly depth?: number;
  /** List onward from this heading. */
  readonly from?: string;
}
export interface ReadInput {
  readonly doc?: string;
  /** A heading anchor: read that heading's section. */
  readonly section?: string;
  /** Any anchor: read onward from it. */
  readonly from?: string;
  /** Default "body". */
  readonly scope?: StoryScope;
  /** Blocks. Default 60, at most 200. A result holds at most about 16,000 characters. */
  readonly limit?: number;
  /** Tables as grids: each row names its cells' anchors and grid columns, merges and pending row and cell changes. */
  readonly grid?: boolean;
}
/** Exactly one of text, regex and style. The handler refuses any other shape with invalid_input. */
export interface SearchQuery {
  readonly text?: string;
  readonly regex?: string;
  readonly style?: string;
  /** exact: text only, which is folded unless exact. Case matters in text and regex unless ignoreCase. */
  readonly exact?: boolean;
  readonly ignoreCase?: boolean;
}
export interface RevertInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly number[];
}
export interface CheckInput {
  readonly doc?: string;
}
/** now: a phrase of the block's text after the change, "" for a deleted block. */
export interface ClaimedChange {
  readonly doc?: string;
  readonly anchor: string;
  readonly now: string;
  readonly summary: string;
}
/** A refused, displaced or unresolved change. on: its anchor, or its call as the ledger names it. */
export interface ClaimedGap {
  readonly what: string;
  readonly why: string;
  readonly on: string;
}
export interface ClaimedQuestion {
  readonly text: string;
  /** At least one. */
  readonly evidence: readonly {
    readonly doc?: string;
    readonly anchor: string;
    readonly quote: string;
  }[];
  /** 2 to 4 concrete alternatives. */
  readonly options: readonly string[];
}
/** The wire shape: one flat object, so the model API accepts the schema. parseClaim turns it into a TurnClaim. */
export interface FinishInput {
  readonly outcome: "edited" | "no_change" | "asked" | "declined";
  readonly changes?: readonly ClaimedChange[];
  readonly notDone?: readonly ClaimedGap[];
  readonly unverified?: readonly string[];
  /** no_change and declined: one of the reasons in TurnClaim. */
  readonly why?: string;
  readonly question?: ClaimedQuestion;
  readonly text?: string;
}

const doc = opt(z.string());
const base = z.number().int().min(0);

export const OutlineInputSchema: Schema<OutlineInput> = z.strictObject({
  doc,
  depth: opt(z.number().int().min(1)),
  from: opt(z.string()),
});
export const ReadInputSchema: Schema<ReadInput> = z.strictObject({
  doc,
  section: opt(z.string()),
  from: opt(z.string()),
  scope: opt(StoryScopeSchema),
  limit: opt(z.number().int().min(1)),
  grid: opt(z.boolean()),
});
export const SearchQuerySchema: Schema<SearchQuery> = z.strictObject({
  text: opt(z.string()),
  regex: opt(z.string()),
  style: opt(z.string()),
  exact: opt(z.boolean()),
  ignoreCase: opt(z.boolean()),
});
export const RevertInputSchema: Schema<RevertInput> = z.strictObject({
  doc,
  base,
  ops: z.array(z.number().int().min(1)),
});
export const CheckInputSchema: Schema<CheckInput> = z.strictObject({ doc });

export const ClaimedChangeSchema: Schema<ClaimedChange> = z.strictObject({
  doc,
  anchor: z.string(),
  now: z.string(),
  summary: z.string(),
});
export const ClaimedGapSchema: Schema<ClaimedGap> = z.strictObject({
  what: z.string(),
  why: z.string(),
  on: z.string(),
});
export const ClaimedQuestionSchema: Schema<ClaimedQuestion> = z.strictObject({
  text: z.string(),
  evidence: z.array(z.strictObject({ doc, anchor: z.string(), quote: z.string() })),
  options: z.array(z.string()),
});
export const FinishInputSchema: Schema<FinishInput> = z.strictObject({
  outcome: z.enum(["edited", "no_change", "asked", "declined"]),
  changes: opt(z.array(ClaimedChangeSchema)),
  notDone: opt(z.array(ClaimedGapSchema)),
  unverified: opt(z.array(z.string())),
  why: opt(z.string()),
  question: opt(ClaimedQuestionSchema),
  text: opt(z.string()),
});
