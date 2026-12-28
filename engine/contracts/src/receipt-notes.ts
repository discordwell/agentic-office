// What a receipt notes beside its changes: a repaired input, an older base, folded look-alikes, an inherited style, a
// block found by its text, atoms a format kept, and notes a new note renumbered.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, DraftRev } from "@agentic-office/types";
import { FoldKindSchema, type FoldKind } from "./ops.ts";
import { ParaFactsSchema, type ParaFacts } from "./para-facts.ts";
import { PlaceSchema, type Place } from "./projection.ts";
import { AnchorIdSchema, DraftRevSchema, opt } from "./schemas.ts";

/** A language and how many styles and runs it is marked on. */
export interface MarkCount {
  readonly tag: string;
  readonly styles: number;
  readonly runs: number;
}
/** How many styles, runs and paragraph marks that stated an old language of the document took the new one. */
export interface Remarked {
  readonly styles: number;
  readonly runs: number;
  readonly marks: number;
}
/** A line whose words keep a typeface or a size of their own where its style's changed. */
export interface KeptLook {
  readonly anchor: AnchorId;
  /** What they keep, in a line's words: "MS Gothic, 14 pt". */
  readonly look: string;
  /** Its words, its number before them. */
  readonly text: string;
  readonly heading?: true;
  /** The table it is a cell's line of. */
  readonly table?: AnchorId;
  /** The numbers of the list whose first line it is keep it, `text` the number; the words do not. */
  readonly numbers?: true;
}

export type ReceiptNote =
  | {
      readonly note: "input_repaired";
      readonly field: string;
      readonly from: string;
      readonly to: string;
      readonly rule:
        | "anchor_braces"
        | "field_alias"
        | "trailing_whitespace"
        | "occurrence_unneeded"
        | "single_for_array"
        /** doc.finish takes no `doc`: with one document in the session, one that names it is dropped. */
        | "one_document"
        /** A deck session's edited or no_change claim takes no `text`: the note is dropped and said. */
        | "note_dropped"
        /** Not written: leaving out `doc` in a one-document session is no repair. It stays so stored receipts parse. */
        | "doc_defaulted";
    }
  | {
      readonly note: "older_base_accepted";
      readonly given: DraftRev;
      readonly current: DraftRev;
      /** The blocks targeted changed since only by this turn's own ops, and each quote still holds. */
      readonly own?: true;
      /** `given` is an earlier turn's draft: what was checked runs from this turn's first draft. */
      readonly turnStart?: DraftRev;
    }
  | { readonly note: "folded"; readonly count: number; readonly kinds: readonly FoldKind[] }
  /** `look`: the direct look it took, the one most of the style's paragraphs carry, in words. */
  | {
      readonly note: "style_inherited";
      readonly style: string;
      readonly from: AnchorId;
      readonly look?: readonly string[];
    }
  /** A block inserted after `from` with no `like` took the style Word gives the paragraph after it. */
  | {
      readonly note: "next_style";
      readonly style: string;
      readonly from: AnchorId;
      readonly look?: readonly string[];
    }
  /**
   * A definition Word has no tracked form for, written directly: a new list's, or a built-in style's. `own`: a new
   * list's in a file made like another, taken from that file's list (DocPolicy.ownLists). `direct`: of a save that
   * tracks nothing, which has no change to reject.
   */
  | {
      readonly note: "definition_added";
      readonly what: "list" | "style";
      readonly name: string;
      readonly own?: true;
      readonly direct?: true;
    }
  /**
   * A tracked save's change of a section's page numbering, written directly: Word lists no change for section
   * properties that differ in page numbering alone, and rejecting all changes leaves it. `was` and `now` are the
   * number its first page shows, null where its numbers go on.
   */
  | { readonly note: "numbering_direct"; readonly was: number | null; readonly now: number | null }
  /** T1: an edit with no anchor found its block by `expect`. */
  | {
      readonly note: "found_by_text";
      readonly expect: string;
      readonly anchor: AnchorId;
      readonly place: Place;
    }
  /** A run format's span held atoms, whose runs were kept as they were. */
  | {
      readonly note: "atoms_unformatted";
      readonly anchor: AnchorId;
      readonly atoms: readonly string[];
    }
  /** Notes a write renumbered, as a new note renumbers those after it: each one's number before and after. */
  | { readonly note: "notes_renumbered"; readonly notes: readonly RenumberedNote[] }
  /** A write changed the numbers: the fields it could not refresh, "the table of contents", "page numbers". */
  | { readonly note: "fields_left"; readonly fields: readonly string[] }
  /**
   * New lines of Hebrew, Arabic or another script written from right to left were given that direction; `language`: the
   * one the document's words of such scripts are checked in from now on, where the write set it.
   */
  | { readonly note: "runs_left"; readonly language?: string }
  /** Lines of such words typed over in others run from the left again. */
  | { readonly note: "runs_right" }
  /**
   * A cross-reference in block `anchor` whose typed number names another clause: it showed `was`, or null, stood there
   * as words, and leads to the block `to` now, whose number and words are `words`; null: to the one it led to.
   */
  | {
      readonly note: "ref_led";
      readonly anchor: AnchorId;
      readonly was: string | null;
      readonly shown: string;
      readonly to: AnchorId | null;
      readonly words: string;
    }
  /**
   * A number typed as words in block `anchor`, the row for a cell's, as if to name a clause, that stays words, as the
   * write changed which clause has it: the block `was` had it before, whose words are `named`, null where the write took
   * it out, and whose number is `number` now, null where none names it alone; `now`, the words of the clause that has
   * it now, null for none.
   */
  | {
      readonly note: "ref_doubt";
      readonly anchor: AnchorId;
      readonly shown: string;
      readonly was: AnchorId;
      readonly named: string | null;
      readonly number: string | null;
      readonly now: string | null;
    }
  /**
   * An update_toc wrote entries whose page numbers no layout checks: `held`, of headings inside a block content
   * control, which take the control's first page; `unnumbered`, in a section whose page numbers the core does not
   * write (chapter numbers, a format it does not compute), or, given pages, on no page drawn.
   */
  | { readonly note: "pages_unchecked"; readonly held: number; readonly unnumbered: number }
  /** The next item of an inserted list item's list, at its level, whose number the insert changed. */
  | { readonly note: "item_renumbered"; readonly anchor: AnchorId; readonly label: string }
  /** A field's value went into the data it is tied to, `name`, and into the fields of these blocks, tied to the same. */
  | { readonly note: "tied_followed"; readonly name: string; readonly anchors: readonly AnchorId[] }
  /** A delete emptied the last paragraph of its container, which keeps one paragraph. */
  /** `between`: it keeps two tables apart, which Word would join. */
  | { readonly note: "paragraph_emptied"; readonly anchor: AnchorId; readonly between?: true }
  /**
   * A thread's range held only deleted words, which Word does not draw: it now starts at these kept words, or with
   * `ends`, ends at them, the kept words after it. `quote`: a new comment's words, which its range takes them in for.
   * `stays`: no deletion holds its reference, so Accept of the deletion leaves it on those words.
   */
  | {
      readonly note: "thread_moved";
      readonly anchor: AnchorId;
      readonly words: string;
      readonly ends?: true;
      readonly quote?: string;
      readonly stays?: true;
    }
  /**
   * A thread no write deleted went with its mark, as Word deletes a comment with it: `by` "accept", an accepted
   * deletion held its mark; "reject", a rejected insertion; "delete", words this write deleted directly. `anchor`: the
   * block whose line listed it, a cell paragraph's row; `words`: the comment's text.
   */
  | {
      readonly note: "comment_taken";
      readonly anchor: AnchorId;
      readonly words: string;
      readonly by: "accept" | "reject" | "delete";
    }
  /** An accepted workbook claim of a range gave no value for these cells, so they were not checked. */
  | { readonly note: "claim_cells_unchecked"; readonly anchor: string; readonly cells: string }
  /** A paragraph style's spacing changed, which its paragraphs follow; written directly, as Word tracks no style. */
  | {
      readonly note: "style_changed";
      readonly style: string;
      readonly before: ParaFacts;
      readonly after: ParaFacts;
      /** The paragraphs of the style in the body. */
      readonly paragraphs: number;
      /** Those in the headers and footers, where there are any. */
      readonly margins?: number;
      /**
       * Its face before and after, as "Calibri 11 pt", when the format set one; and the lines whose words keep a
       * typeface or size of their own, by that look. `own`: how many did, as a receipt of an earlier version says it.
       */
      readonly face?: { readonly before: string; readonly after: string };
      readonly kept?: readonly KeptLook[];
      readonly own?: number;
      /** Of a save that tracks nothing, which has no change to call untracked. */
      readonly direct?: true;
      /** Words that stated its old typeface or size themselves went along, each by a tracked change. */
      readonly along?: true;
    }
  /**
   * A style no paragraph of the document had, first given to `anchor`: what it draws as, and what the paragraph
   * drew as before, in words such as "Calibri Light 16 pt colour 2F5496"; none for one the same save wrote.
   */
  | {
      readonly note: "style_first_use";
      readonly style: string;
      readonly anchor: AnchorId;
      readonly draws: string;
      readonly was?: string;
      /** The alignment its paragraphs agreed on before, when the style draws another. */
      readonly align?: "left" | "center" | "right" | "justify";
      /** What the style drew as before the write, in the same words, where the file defined it. */
      readonly defined?: string;
      /** Each other paragraph given it whose colour, weight or slant it changes: what that one drew as before. */
      readonly others?: readonly { readonly anchor: AnchorId; readonly was: string }[];
      /** Made bold only to stand apart from the body, where its paragraphs' look would draw it as the body. */
      readonly apart?: true;
    }
  /** Empty paragraphs a delete took, which spaced the text: the spacing they gave is gone. */
  | { readonly note: "spacers_removed"; readonly count: number; readonly anchor: AnchorId }
  /** An existing table's look as a table format left it: its style, and its borders in words. */
  | {
      readonly note: "table_styled";
      readonly anchor: AnchorId;
      readonly style: string;
      /** Its style is the document's default, which the table does not name. */
      readonly byDefault?: true;
      readonly borders: string;
      /** The rows a format let or stopped breaking across pages. */
      readonly rows?: { readonly count: number; readonly whole: boolean };
      /** The first row made to repeat at the top of each page, or made not to. */
      readonly header?: boolean;
      /**
       * Written under the author's own pending change of the table from an earlier save, which stays: rejecting it
       * takes this write back too.
       */
      readonly pending?: true;
    }
  /**
   * A change of the document's language: the languages it took off styles and runs, those left marked in another
   * language than `language`, the document's after it as the properties line shows it, the old languages it replaced
   * (`from`) and on how many styles, runs and paragraph marks, and in a tracked save that the default's and the
   * styles' were written directly, as Word tracks no change of them.
   */
  | {
      readonly note: "languages_marked";
      readonly language: string;
      readonly off: readonly MarkCount[];
      readonly left: readonly MarkCount[];
      readonly from?: string;
      readonly remarked?: Remarked;
      readonly untracked?: true;
    }
  /** A table a change of its section's text width took with it, each column keeping its share: its width in points. */
  | {
      readonly note: "table_refit";
      readonly anchor: AnchorId;
      readonly was: number;
      readonly now: number;
    }
  /** A new table's look as written: its style, its borders in words, its cells' style, face and size. */
  | {
      readonly note: "table_look";
      /** The insert's anchor, and which side of it the table went. */
      readonly anchor: AnchorId;
      readonly where: "before" | "after";
      readonly style: string;
      /** Its style is the document's default, which the table does not name. */
      readonly byDefault?: true;
      readonly borders: string;
      readonly cells: string;
      readonly face: string | null;
      readonly points: number;
      /** The table whose look the new one follows. */
      readonly like: AnchorId | null;
      /** Whose whole look it has: that table's, or a table's of the file the document was made like (`like` null). */
      readonly whose?: "table" | "file";
      /** Points the columns' longest words need past the text width, which the widest columns break. */
      readonly over?: number;
      /** Its header row's fill, where it had no table of the document's to follow. */
      readonly shade?: string;
      /** Its header row's words are bold, where it had no table of the document's to follow. */
      readonly bold?: true;
      /** How many of its rows total others and are bold for it. */
      readonly totals?: number;
      /** The columns, from 1, that hold figures and are right-aligned. */
      readonly right?: readonly number[];
      /** Whether its first row is a header row, repeated on each page it runs onto. */
      readonly header?: boolean;
      /** Why its first row is none: its rows are labels with blanks to fill in, it holds no words, or its line says no lines. */
      readonly noHead?: "blanks" | "empty" | "unlined";
      /** The look words its ⟦table⟧ line wrote, which it took (NewBlock.lined). */
      readonly taken?: readonly string[];
      /** What that line asked in words no save reads, each quoted with why (TableLined.left). */
      readonly left?: readonly string[];
    };
export interface RenumberedNote {
  readonly kind: "fn" | "en";
  readonly was: number;
  readonly now: number;
}
const count = z.number().int().min(0);
const MarkCountSchema: Schema<MarkCount> = z.strictObject({
  tag: z.string(),
  styles: count,
  runs: count,
});
const RemarkedSchema: Schema<Remarked> = z.strictObject({
  styles: count,
  runs: count,
  marks: count,
});
const KeptLookSchema: Schema<KeptLook> = z.strictObject({
  anchor: AnchorIdSchema,
  look: z.string(),
  text: z.string(),
  heading: opt(z.literal(true)),
  table: opt(AnchorIdSchema),
  numbers: opt(z.literal(true)),
});

export const ReceiptNoteSchema: Schema<ReceiptNote> = z.union([
  z.strictObject({
    note: z.literal("input_repaired"),
    field: z.string(),
    from: z.string(),
    to: z.string(),
    rule: z.enum([
      "anchor_braces",
      "field_alias",
      "trailing_whitespace",
      "occurrence_unneeded",
      "single_for_array",
      "one_document",
      "note_dropped",
      "doc_defaulted",
    ]),
  }),
  z.strictObject({
    note: z.literal("older_base_accepted"),
    given: DraftRevSchema,
    current: DraftRevSchema,
    own: opt(z.literal(true)),
    turnStart: opt(DraftRevSchema),
  }),
  z.strictObject({
    note: z.literal("folded"),
    count: z.number().int().min(1),
    kinds: z.array(FoldKindSchema),
  }),
  z.strictObject({
    note: z.literal("style_inherited"),
    style: z.string(),
    from: AnchorIdSchema,
    look: opt(z.array(z.string())),
  }),
  z.strictObject({
    note: z.literal("next_style"),
    style: z.string(),
    from: AnchorIdSchema,
    look: opt(z.array(z.string())),
  }),
  z.strictObject({
    note: z.literal("definition_added"),
    what: z.enum(["list", "style"]),
    name: z.string(),
    own: opt(z.literal(true)),
    direct: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("numbering_direct"),
    was: z.number().int().nullable(),
    now: z.number().int().nullable(),
  }),
  z.strictObject({
    note: z.literal("found_by_text"),
    expect: z.string(),
    anchor: AnchorIdSchema,
    place: PlaceSchema,
  }),
  z.strictObject({
    note: z.literal("atoms_unformatted"),
    anchor: AnchorIdSchema,
    atoms: z.array(z.string()),
  }),
  z.strictObject({
    note: z.literal("notes_renumbered"),
    notes: z
      .array(
        z.strictObject({
          kind: z.enum(["fn", "en"]),
          was: z.number().int().min(1),
          now: z.number().int().min(1),
        }),
      )
      .min(1),
  }),
  z.strictObject({ note: z.literal("fields_left"), fields: z.array(z.string()).min(1) }),
  z.strictObject({ note: z.literal("runs_left"), language: z.exactOptional(z.string()) }),
  z.strictObject({ note: z.literal("runs_right") }),
  z.strictObject({
    note: z.literal("ref_led"),
    anchor: AnchorIdSchema,
    was: z.nullable(z.string()),
    shown: z.string(),
    to: z.nullable(AnchorIdSchema),
    words: z.string(),
  }),
  z.strictObject({
    note: z.literal("ref_doubt"),
    anchor: AnchorIdSchema,
    shown: z.string(),
    was: AnchorIdSchema,
    named: z.nullable(z.string()),
    number: z.nullable(z.string()),
    now: z.nullable(z.string()),
  }),
  z.strictObject({
    note: z.literal("pages_unchecked"),
    held: z.number().int().min(0),
    unnumbered: z.number().int().min(0),
  }),
  z.strictObject({ note: z.literal("tied_followed"), name: z.string(), anchors: z.array(AnchorIdSchema) }),
  z.strictObject({ note: z.literal("paragraph_emptied"), anchor: AnchorIdSchema, between: opt(z.literal(true)) }),
  z.strictObject({
    note: z.literal("thread_moved"),
    anchor: AnchorIdSchema,
    words: z.string(),
    ends: opt(z.literal(true)),
    quote: opt(z.string()),
    stays: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("comment_taken"),
    anchor: AnchorIdSchema,
    words: z.string(),
    by: z.enum(["accept", "reject", "delete"]),
  }),
  z.strictObject({ note: z.literal("item_renumbered"), anchor: AnchorIdSchema, label: z.string() }),
  z.strictObject({
    note: z.literal("claim_cells_unchecked"),
    anchor: z.string(),
    cells: z.string(),
  }),
  z.strictObject({
    note: z.literal("style_changed"),
    style: z.string(),
    before: ParaFactsSchema,
    after: ParaFactsSchema,
    paragraphs: z.number().int().min(0),
    margins: opt(z.number().int().min(1)),
    face: opt(z.strictObject({ before: z.string(), after: z.string() })),
    kept: opt(z.array(KeptLookSchema)),
    own: opt(z.number().int().min(0)),
    direct: opt(z.literal(true)),
    along: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("style_first_use"),
    style: z.string(),
    anchor: AnchorIdSchema,
    draws: z.string(),
    was: opt(z.string()),
    align: opt(z.enum(["left", "center", "right", "justify"])),
    defined: opt(z.string()),
    others: opt(z.array(z.strictObject({ anchor: AnchorIdSchema, was: z.string() }))),
    apart: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("spacers_removed"),
    count: z.number().int().min(1),
    anchor: AnchorIdSchema,
  }),
  z.strictObject({
    note: z.literal("table_styled"),
    anchor: AnchorIdSchema,
    style: z.string(),
    byDefault: opt(z.literal(true)),
    borders: z.string(),
    rows: opt(z.strictObject({ count: z.number().int().min(1), whole: z.boolean() })),
    header: opt(z.boolean()),
    pending: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("languages_marked"),
    language: z.string(),
    off: z.array(MarkCountSchema),
    left: z.array(MarkCountSchema),
    from: opt(z.string()),
    remarked: opt(RemarkedSchema),
    untracked: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("table_refit"),
    anchor: AnchorIdSchema,
    was: z.number(),
    now: z.number(),
  }),
  z.strictObject({
    note: z.literal("table_look"),
    anchor: AnchorIdSchema,
    where: z.enum(["before", "after"]),
    style: z.string(),
    byDefault: opt(z.literal(true)),
    borders: z.string(),
    cells: z.string(),
    face: z.string().nullable(),
    points: z.number(),
    like: z.union([AnchorIdSchema, z.null()]),
    whose: opt(z.enum(["table", "file"])),
    over: opt(z.number()),
    shade: opt(z.string()),
    bold: opt(z.literal(true)),
    totals: opt(z.number()),
    right: opt(z.array(z.number())),
    header: opt(z.boolean()),
    noHead: opt(z.enum(["blanks", "empty", "unlined"])),
    taken: opt(z.array(z.string())),
    left: opt(z.array(z.string())),
  }),
]);
