// The change card: what a turn changed, counted from the base and the draft, never from the claim, with what did
// not land and what no check covers.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import type { AnchorId, CallId, StoryScope } from "@agentic-office/types";
import { ConstructCountsSchema, type ConstructCounts } from "./construct-checks.ts";
import {
  DisplacedOpSchema,
  OpenRefusalSchema,
  type DisplacedOp,
  type OpenRefusal,
} from "./ledger.ts";
import { StoryPlaceSchema, type StoryPlace } from "./placement.ts";
import { AnchorIdSchema, opt, StoryScopeSchema } from "./schemas.ts";

export interface NotChecked {
  readonly what: "page_layout" | "word_opens_without_repair" | "render" | "spelling";
  readonly why: string;
}
export type NotDone =
  | { readonly kind: "refused"; readonly refusal: OpenRefusal }
  | { readonly kind: "displaced"; readonly op: DisplacedOp }
  | { readonly kind: "unknown"; readonly call: CallId };
export interface NotTracked {
  readonly anchor: AnchorId;
  /** A list or style definition is listed under the first block that uses it. */
  readonly what: "link" | "control" | "list" | "style";
}
/** Computed from the base and the draft, never from the claim. */
export interface ChangeCard {
  readonly doc: string;
  readonly tracked: number;
  /**
   * The tracked changes of this turn's author pending in the document after the turn, counted as `tracked` is. Present
   * only when more than `tracked`: the document held some before the turn, and the card says whose it counts.
   */
  readonly pending?: number;
  /** Other authors' revisions the turn accepted or rejected, counted apart from its own tracked changes. */
  readonly decided: number;
  /** Each pending change of others the turn decided: accepted or rejected, whose, and what kind. */
  readonly review?: readonly {
    readonly choice: "accept" | "reject";
    readonly author: string;
    readonly kind: string;
  }[];
  /** Blocks whose text changed, inserted or deleted. */
  readonly blocks: number;
  /** Blocks whose formatting alone changed (doc.format), counted apart from text changes. */
  readonly formatted: number;
  readonly sections: readonly string[];
  readonly words: { readonly inserted: number; readonly deleted: number };
  /** Table rows and columns the turn added and deleted, a new table's included. */
  readonly rows: { readonly added: number; readonly deleted: number };
  readonly columns: { readonly added: number; readonly deleted: number };
  /** New threads, replies, and threads newly resolved. Comments are not tracked changes. */
  readonly comments: {
    readonly added: number;
    readonly replies: number;
    readonly resolved: number;
  };
  /** Notes, links, controls, fills and entries the turn wrote. */
  readonly constructs: ConstructCounts;
  /**
   * In tracked mode, the links, content controls, list definitions and style definitions the turn wrote: Word has no
   * tracked form for them, so they are written directly and listed here. Empty in direct mode.
   */
  readonly notTracked: readonly NotTracked[];
  /** Numbers, dates and amounts that changed. */
  readonly figures: readonly {
    readonly anchor: AnchorId;
    readonly before: string;
    readonly after: string;
  }[];
  readonly notDone: readonly NotDone[];
  readonly notChecked: readonly NotChecked["what"][];
  /**
   * A file doc.create made this turn: what it holds, its paragraphs and each table's rows, said in place of the
   * changes, which count against an empty file. Figures are left out.
   */
  readonly made?: { readonly paragraphs: number; readonly tables: readonly number[] };
  /**
   * Each paragraph style whose look the turn changed, which every paragraph of it takes, with what differs now, as
   * "8 pt after". A style change changes no block's text. Absent: none changed.
   */
  readonly styles?: readonly { readonly style: string; readonly now: readonly string[] }[];
  /** Each header and footer whose text the turn changed, with where it shows. Absent: none changed. */
  readonly headersFooters?: readonly {
    readonly scope: StoryScope;
    readonly shows: readonly StoryPlace[];
  }[];
  /**
   * What Word draws wrong that the turn made, each at its block: words a fixed height cuts off, a heading a break
   * leaves alone at a page's foot. `before`: the base had it there too, and the turn rewrote its words. `hair`: whole,
   * by less room than Word may need. Absent: none.
   */
  readonly drawn?: readonly {
    readonly anchor: AnchorId;
    readonly text: string;
    readonly before?: true;
    readonly hair?: true;
  }[];
  /**
   * All that Word draws wrong in the document as the turn leaves it, what the base had among it, for a check that
   * asks what still stands. `place`: where in its block, as "cell 2". Absent: none.
   */
  readonly drawnNow?: readonly { readonly anchor: AnchorId; readonly place: string; readonly text: string }[];
}
export const NotCheckedSchema: Schema<NotChecked> = z.strictObject({
  what: z.enum(["page_layout", "word_opens_without_repair", "render", "spelling"]),
  why: z.string(),
});
export const NotDoneSchema: Schema<NotDone> = z.union([
  z.strictObject({ kind: z.literal("refused"), refusal: OpenRefusalSchema }),
  z.strictObject({ kind: z.literal("displaced"), op: DisplacedOpSchema }),
  z.strictObject({ kind: z.literal("unknown"), call: CallIdSchema }),
]);
const words = z.number().int().min(0);
export const ChangeCardSchema: Schema<ChangeCard> = z.strictObject({
  doc: z.string(),
  tracked: words,
  pending: opt(words),
  decided: words,
  review: opt(
    z.array(
      z.strictObject({
        choice: z.enum(["accept", "reject"]),
        author: z.string(),
        kind: z.string(),
      }),
    ),
  ),
  blocks: words,
  formatted: words,
  sections: z.array(z.string()),
  words: z.strictObject({ inserted: words, deleted: words }),
  rows: z.strictObject({ added: words, deleted: words }),
  columns: z.strictObject({ added: words, deleted: words }),
  comments: z.strictObject({ added: words, replies: words, resolved: words }),
  constructs: ConstructCountsSchema,
  // A card stored before notTracked existed lists none.
  notTracked: z
    .array(
      z.strictObject({
        anchor: AnchorIdSchema,
        what: z.enum(["link", "control", "list", "style"]),
      }),
    )
    .default([]),
  figures: z.array(
    z.strictObject({ anchor: AnchorIdSchema, before: z.string(), after: z.string() }),
  ),
  notDone: z.array(NotDoneSchema),
  notChecked: z.array(z.enum(["page_layout", "word_opens_without_repair", "render", "spelling"])),
  made: opt(z.strictObject({ paragraphs: words, tables: z.array(words) })),
  styles: opt(z.array(z.strictObject({ style: z.string(), now: z.array(z.string()) }))),
  headersFooters: opt(
    z.array(z.strictObject({ scope: StoryScopeSchema, shows: z.array(StoryPlaceSchema) })),
  ),
  drawn: opt(
    z.array(
      z.strictObject({
        anchor: AnchorIdSchema,
        text: z.string(),
        before: opt(z.literal(true)),
        hair: opt(z.literal(true)),
      }),
    ),
  ),
  drawnNow: opt(z.array(z.strictObject({ anchor: AnchorIdSchema, place: z.string(), text: z.string() }))),
});
