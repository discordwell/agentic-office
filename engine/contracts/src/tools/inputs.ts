// The wire schemas, and doc.comment's. Each is one flat object at the root with no root combinator, so every model API
// accepts it. Unknown fields are refused here; the handler repairs near misses before it parses (ReceiptNote).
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
/** limit: default 20, at most 100. */
export interface SearchInput {
  readonly doc?: string;
  readonly query: SearchQuery;
  readonly within?: string;
  readonly limit?: number;
}
export interface EditItem {
  readonly anchor: string;
  readonly expect: string;
  readonly replace: string;
  readonly occurrence?: number;
  readonly exact?: boolean;
}
export interface EditInput {
  readonly doc?: string;
  readonly base: number;
  readonly edits: readonly EditItem[];
  readonly note?: string;
}
/**
 * One new block: a paragraph's `text`; or `cells`, a row's texts at a row anchor or a column's, one per row from the
 * top, at a cell anchor; or `rows`, a new table's texts row by row, at a paragraph anchor. Exactly one of the three.
 */
export interface InsertItem {
  readonly text?: string;
  readonly cells?: readonly string[];
  readonly rows?: readonly (readonly string[])[];
  readonly like?: string;
  /** With `rows`: each column's share of the text width, such as [3, 1, 1]. */
  readonly widths?: readonly number[];
  /** With `rows`: a table style the document defines. */
  readonly tableStyle?: string;
}
export interface InsertInput {
  readonly doc?: string;
  readonly base: number;
  readonly where: "before" | "after";
  readonly anchor: string;
  readonly blocks: readonly InsertItem[];
  readonly note?: string;
}
export interface DeleteInput {
  readonly doc?: string;
  readonly base: number;
  readonly targets: readonly { readonly anchor: string; readonly expect: string }[];
  readonly note?: string;
}
export interface RevertInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly number[];
}
/**
 * doc.review's wire shape, flat for every model API. action "list" lists pending changes, the filters narrowing
 * them; "accept" and "reject" decide exactly one selection: keys, or author (with date for one turn), or all.
 */
export interface ReviewInput {
  readonly doc?: string;
  /** Required to accept or reject: the draft number from your latest result. */
  readonly base?: number;
  readonly action: "list" | "accept" | "reject";
  readonly keys?: readonly string[];
  readonly author?: string;
  /** With author: the w:date of one turn's changes, as a pending change lists it. */
  readonly date?: string;
  readonly all?: boolean;
  readonly note?: string;
}
/**
 * One comment write. add: `expect` and `text`. reply: `comment` (words of one comment of the thread) and `text`.
 * resolve: `comment`. `anchor` is the block the thread is listed under; `occurrence` picks one of several matches.
 */
export interface CommentItem {
  readonly action: "add" | "reply" | "resolve";
  readonly anchor: string;
  readonly expect?: string;
  readonly occurrence?: number;
  readonly comment?: string;
  readonly text?: string;
}
/** Flat at the root, so every model API accepts it. All or none. */
export interface CommentInput {
  readonly doc?: string;
  readonly base: number;
  readonly comments: readonly CommentItem[];
  readonly note?: string;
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
const note = opt(z.string());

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
export const SearchInputSchema: Schema<SearchInput> = z.strictObject({
  doc,
  query: SearchQuerySchema,
  within: opt(z.string()),
  limit: opt(z.number().int().min(1)),
});
export const EditItemSchema: Schema<EditItem> = z.strictObject({
  anchor: z.string(),
  expect: z.string(),
  replace: z.string(),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
});
export const EditInputSchema: Schema<EditInput> = z.strictObject({
  doc,
  base,
  edits: z.array(EditItemSchema),
  note,
});
export const InsertItemSchema: Schema<InsertItem> = z.strictObject({
  text: opt(z.string()),
  cells: opt(z.array(z.string())),
  rows: opt(z.array(z.array(z.string()))),
  like: opt(z.string()),
  widths: opt(z.array(z.number().positive())),
  tableStyle: opt(z.string()),
});
export const InsertInputSchema: Schema<InsertInput> = z.strictObject({
  doc,
  base,
  where: z.enum(["before", "after"]),
  anchor: z.string(),
  blocks: z.array(InsertItemSchema),
  note,
});
export const DeleteInputSchema: Schema<DeleteInput> = z.strictObject({
  doc,
  base,
  targets: z.array(z.strictObject({ anchor: z.string(), expect: z.string() })),
  note,
});
export const RevertInputSchema: Schema<RevertInput> = z.strictObject({
  doc,
  base,
  ops: z.array(z.number().int().min(1)),
});
export const CommentItemSchema: Schema<CommentItem> = z.strictObject({
  action: z.enum(["add", "reply", "resolve"]),
  anchor: z.string(),
  expect: opt(z.string()),
  occurrence: opt(z.number().int().min(1)),
  comment: opt(z.string()),
  text: opt(z.string()),
});
export const CommentInputSchema: Schema<CommentInput> = z.strictObject({
  doc,
  base,
  comments: z.array(CommentItemSchema),
  note,
});
export const CheckInputSchema: Schema<CheckInput> = z.strictObject({ doc });
export const ReviewInputSchema: Schema<ReviewInput> = z.strictObject({
  doc,
  base: opt(base),
  action: z.enum(["list", "accept", "reject"]),
  keys: opt(z.array(z.string())),
  author: opt(z.string()),
  date: opt(z.string()),
  all: opt(z.boolean()),
  note,
});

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
