// The folder's types: a document laid out as text files that the agent edits with its own file tools, and the save
// that turns what changed into the core's operations. Values that cross a process have schemas: doc_save's result
// over the socket (the failed edits the driver reports: failed-edit.ts).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type {
  AnchorId,
  DocOp,
  DraftRev,
  FileId,
  MarkSpan,
  NewBlock,
  NewStory,
  OpId,
  Sha256,
  RowHeight,
  TypedSpan,
} from "@agentic-office/types";
import type { EquationPart } from "../marks/equation.ts";
import type { Script } from "../marks/scripts.ts";
import { FinishResultSchema, type FinishResult } from "../claim.ts";
import { FoldKindSchema, type FoldKind } from "../ops.ts";
import {
  MarkSchema,
  type InlineToken,
  type Mark,
  type ProjectedBlock,
  type RunLook,
} from "../projection.ts";
import type { PendingChange } from "../pending.ts";
import { AppliedSchema, type Applied } from "../receipt.ts";
import {
  CapabilitySchema,
  RefusalReasonSchema,
  type Capability,
  type RefusalReason,
} from "../refusal.ts";
import { AnchorIdSchema, OpIdSchema, opt } from "../schemas.ts";
import { POINTING_KINDS, type FieldSpan, type Pointing } from "./pointing.ts";

/** person: the document as a person reads it. parts: the package's own XML parts, as a control. */
export type FolderShape = "person" | "parts";
/** "body.md" or "body/03-appeals.md", and a line from 1 as Read numbers it. */
export interface LineAt {
  readonly file: string;
  readonly line: number;
}
/** UTF-8 text with "\n" line ends and a final newline. */
export interface FolderFile {
  readonly path: string;
  readonly editable: boolean;
  /** Why the agent may not change it: the reason README.md, the file's first line and the hook give. */
  readonly why: string | null;
  /**
   * A file of no lines the agent may still write, which a save reads on its own: styles.md when a save can space a
   * style. The hook and the fence pass it by.
   */
  readonly writable?: true;
  readonly text: string;
  readonly sha256: Sha256;
}
/** One block the base rendered. cells: a row's cell paragraph anchors by grid place; ao prints all but a cell's first. */
export interface FolderBaseBlock {
  readonly at: LineAt;
  readonly block: ProjectedBlock;
  readonly cells: readonly (readonly AnchorId[])[] | null;
}
/**
 * A text block's faces: what its paragraph style gives, and its line's own hand-set face, which its [ ] shows; a
 * cell's own is its table's, shown on the ⟦table⟧ line. A span shows where a word's face differs from own.
 */
export interface LineFaces {
  readonly style: RunLook;
  readonly own: RunLook;
  /** The scripts its words, or its table's, are written in, each drawn in a typeface of its own; absent for Latin alone. */
  readonly scripts?: readonly Script[];
  /** What its paragraph's mark, which draws a number before the words, states of its own; absent where it states nothing. */
  readonly mark?: RunLook;
  /** The points its number is drawn in where the mark states another size than the words have: its [ ] shows it. */
  readonly number?: number;
}
/** The page kinds a header-footer.md line may name, as the document sets them (core/wml/sections.ts). */
export interface OwnPages {
  /** The sections, from 1, whose first page has its own header and footer: Word's Different First Page. */
  readonly first: readonly number[];
  /** Even pages have their own: Word's Different Odd & Even Pages. */
  readonly even: boolean;
}
/** The row a new row copies; `body`: a header row, copied as a body row of it (NewBlock.body). */
export interface RowModel {
  readonly row: AnchorId;
  readonly body?: true;
}
/** Blocks something is so of, asked by their anchors. */
export type Marked = Pick<ReadonlySet<AnchorId>, "has">;
/** What the host rendered at the turn's start or the last save. Kept by the host, never on the agent's disk. */
export interface FolderBase {
  readonly doc: FileId;
  readonly draft: DraftRev;
  readonly shape: FolderShape;
  readonly files: readonly FolderFile[];
  readonly blocks: ReadonlyMap<AnchorId, FolderBaseBlock>;
  /** The changes the body's end lists, under no block: the last section's. */
  readonly end?: readonly PendingChange[];
  /** Each caption directly above a table that does not keep with it, for a save that keeps it (ao, diff/captions.ts). */
  readonly captions?: readonly AnchorId[];
  /** The table rows whose every paragraph keeps with the next, by the row's anchor. */
  readonly rowKeeps?: Marked;
  /** Each text block's and table's faces, where the folder shows hand-set faces (ao). */
  readonly faces?: ReadonlyMap<AnchorId, LineFaces>;
  /** Each paragraph's style's own marks, by its anchor: its line prints only marks beyond them. */
  readonly styleMarks?: ReadonlyMap<AnchorId, readonly Mark[]>;
  /** The lines that point at nothing: a field whose bookmark the file lacks, a break before a blank page (ao). */
  readonly pointing?: readonly Pointing[];
  /** The body's fields over more than one paragraph, each by the blocks it spans (ao). */
  readonly spans?: readonly FieldSpan[];
  /** The tokens of the body's fields a save can copy to another line (ao). */
  readonly copies?: readonly string[];
  /** Each line's equations, in the order it shows them, as the parts of their forms; null where one shows none. */
  readonly equations?: ReadonlyMap<AnchorId, readonly (readonly EquationPart[] | null)[]>;
  /** Which sections' first pages, and whether even pages, draw a header and footer of their own. */
  readonly ownPages?: OwnPages;
  /** Each body list item's indent as look words, which its line does not show: the list sets it (ao). */
  readonly listIndents?: ReadonlyMap<AnchorId, readonly string[]>;
  /** The body's list items their paragraph style alone numbers, as List Bullet does: a line naming it is one (ao). */
  readonly styleListed?: Marked;
  /** The names of the body's bookmarks a link may lead to, in order. */
  readonly bookmarks?: readonly string[];
  /** The paragraphs that hold an end of a bookmark. */
  readonly bookmarked?: Marked;
  /** Those of them that would lose a place the document leads to as a tracked change moves them. */
  readonly held?: ReadonlySet<AnchorId>;
  /** The body's paragraphs that a direct save can take elsewhere as they stand, with their notes and pictures. */
  readonly asItIs?: Marked;
  /** The paragraph each floating object stands in, by the object's anchor, where it shows words: its line is above. */
  readonly standsOn?: ReadonlyMap<AnchorId, AnchorId>;
  /** The page count the file keeps (docProps/app.xml), a new NUMPAGES field's stored result where none is typed. */
  readonly pageCount?: number;
  /** Each paragraph style's space before and after, in points, by the name a line's tag gives it (ao). */
  readonly gaps?: ReadonlyMap<string, StyleGap>;
  /** Each paragraph style no line shows, as its styles.md row would read, by its name: a typed row's base (ao). */
  readonly unseenRows?: ReadonlyMap<string, string>;
}
/** A paragraph style's space before and after its paragraphs, in points. */
export interface StyleGap {
  readonly before: number;
  readonly after: number;
}
/**
 * A cell paragraph's own form, as a block line's: the style tag of its [ ], a heading's or list item's marker, its
 * shown ⟨label⟩, and the line its [like {anchor}] names.
 */
export interface CellForm {
  readonly tag?: string;
  readonly marker?: { readonly m: "heading" | "item"; readonly level: number };
  readonly label?: string;
  readonly like?: AnchorId;
}
/** One parsed line of a body file. anchor "new": a line with no anchor. */
export type FolderLine =
  | {
      readonly kind: "block";
      readonly at: LineAt;
      readonly anchor: AnchorId | "new";
      readonly meta: readonly string[];
      readonly marker: { readonly m: "heading" | "item"; readonly level: number } | null;
      readonly label: string | null;
      readonly text: readonly InlineToken[];
    }
  | {
      readonly kind: "row";
      readonly at: LineAt;
      readonly anchor: AnchorId | "new";
      /** By grid place, then the cell's paragraphs; as `cells`, each one's {anchor} and [indent and tab words]. */
      readonly cells: readonly (readonly (readonly InlineToken[])[])[];
      readonly ids?: readonly (readonly (AnchorId | null)[])[];
      readonly looks?: readonly (readonly (readonly string[])[])[];
      /** By grid place: the fill its [ ] gives, upper-case hex or "none", null for none; absent where none does. */
      readonly fills?: readonly (string | null)[];
      /** By grid place: ⟨merged above⟩, the cell continuing the vertical merge above it; absent where none is. */
      readonly above?: readonly boolean[];
      /** As `cells`: each paragraph's style tag, marker and label, null where it has none; absent where none has. */
      readonly forms?: readonly (readonly (CellForm | null)[])[];
      /** Indented under the row above it: a row of a table in that row's cell. */
      readonly nested?: true;
      /** Right under the rule Markdown has below a table's first row, whose line holds nothing. */
      readonly underRule?: true;
      /** How many {anchor}+ lines go on with it. */
      readonly goesOn?: number;
      /** Its height, as its line's [height …] before its first "|" writes it; absent where the line writes none. */
      readonly height?: RowHeight;
    }
  | {
      readonly kind: "fixed";
      readonly at: LineAt;
      /** "new": a section break typed as a new line, or the body's last line, which holds no block. */
      readonly anchor: AnchorId | "new";
      readonly raw: string;
      /** The words in [ ] before a table's or a section's line: its look, or its page setup. */
      readonly meta?: readonly string[];
      /** Indented under the row above it: the line of a table in that row's cell. */
      readonly nested?: true;
    }
  | {
      readonly kind: "attach";
      readonly at: LineAt;
      readonly owner: AnchorId | null;
      readonly raw: string;
    };
/** One difference between the base and the agent's folder. format: only when expressible holds it. */
export type FolderChange =
  | {
      readonly c: "text";
      readonly anchor: AnchorId;
      readonly at: LineAt;
      readonly before: string;
      readonly after: string;
      readonly exact: boolean;
      /** The spans of `after` written with the marks the line gives them (FolderSwitches.newWordMarks). */
      readonly marks?: readonly TypedSpan[];
      /** The field tokens `after` adds, each a copy of a field of the body (ReplaceText.fields). */
      readonly fields?: readonly string[];
      /** What `after` has in ⟦ ⟧ as words (ReplaceText.words). */
      readonly words?: readonly string[];
    }
  | {
      readonly c: "inserted";
      readonly at: readonly LineAt[];
      readonly after: AnchorId | null;
      readonly before: AnchorId | null;
      readonly blocks: readonly NewBlock[];
      /**
       * Format operations on the new blocks once they exist: a block's anchor is "@" and its index in `blocks`,
       * which the save fills with the anchor the core mints for it; a new table's cell paragraph "@rRcC" by its row
       * and grid place, and an insert after one its blocks "@rRcC.N" (plan/pending.ts).
       */
      readonly formats?: readonly DocOp[];
      /**
       * The styles.md lines whose style's change `formats` holds, written through a new block: each is written with
       * the insert or waits with it, as typed.
       */
      readonly rows?: readonly LineAt[];
      /**
       * The ⟦end of the document⟧ line, when `formats` holds its set_section, on the first new block of the last
       * section: its receipt line stands there.
       */
      readonly ends?: LineAt;
      /**
       * A header or footer the save gives the section that holds `section`, or that follows it (`next`, SetSection.after),
       * which the blocks go into (set_section make), the first into its one paragraph; `after` and `before` are then
       * null.
       */
      readonly into?: {
        readonly section: AnchorId;
        readonly next?: true;
        readonly story: NewStory;
      };
    }
  | {
      readonly c: "deleted";
      readonly anchors: readonly AnchorId[];
      readonly was: readonly LineAt[];
      /** Paragraphs moved into new cells, whose copies take their style and list first: deleted after them. */
      readonly copied?: true;
      /** Direct, the pending deletions the lines hold, whose struck words go with them: accepted first. */
      readonly struck?: readonly PendingChange[];
    }
  | {
      readonly c: "rows" | "column";
      readonly table: AnchorId;
      readonly at: LineAt;
      readonly change: "added" | "deleted";
      readonly index: number;
      readonly cells: readonly string[];
      /** A new row's marked spans, cell by cell, as NewBlock.cellMarks. */
      readonly marks?: readonly (readonly MarkSpan[])[];
      /** A new row's or column's cells' fills, as NewBlock.fills. */
      readonly fills?: readonly (string | null)[];
      /** The rows whose words' looks the new cells take, as NewBlock.cellsLike. */
      readonly cellsLike?: readonly (AnchorId | "plain" | null)[];
      /** The new cells the cell before each covers, as NewBlock.covered. */
      readonly covered?: readonly boolean[];
      /** The new cells merged down their columns, as NewBlock.merges. */
      readonly merges?: readonly ("restart" | "continue" | null)[];
      /** A new row's height its line writes, as NewBlock.heights; absent: the row it copies'. */
      readonly heights?: readonly (RowHeight | null)[];
      /** The field tokens the new cells copy, each a copy of a field of the body (NewBlock.fields). */
      readonly fields?: readonly string[];
      /** A new row's cells' paragraphs' operations once it exists, as an insert's `formats` (plan/pending.ts). */
      readonly formats?: readonly DocOp[];
      /** The styles.md lines whose style's change `formats` holds, as an insert's `rows`. */
      readonly rows?: readonly LineAt[];
      /** A moved row's own row, which the new row copies; absent: `model`'s. */
      readonly like?: AnchorId;
      /** With `like`: it stands where it did, written again with its cells merged across columns. */
      readonly remade?: true;
      /** The row a row that is not moved copies; absent: no row of the table can be copied but the one beside it. */
      readonly model?: RowModel;
      /**
       * An added column of several: the base grid place of the first row's cell it goes beside, and on which side;
       * absent: after the cell at `index - 1`, or before the first at index 0.
       */
      readonly beside?: { readonly base: number; readonly where: "before" | "after" };
    }
  | {
      /** A table moved whole with its lines: `at` its own line. */
      readonly c: "moved";
      readonly anchor: AnchorId;
      readonly at: LineAt;
      readonly from: LineAt;
      readonly after: AnchorId | null;
      readonly before: AnchorId | null;
      /** A new line this save writes that it goes beside, in place of `after` and `before`. */
      readonly beside?: { readonly at: LineAt; readonly where: "before" | "after" };
      readonly apart?: NonNullable<NewBlock["apart"]>;
      /** Its changes stay tracked: a copy goes in, and the table is deleted where it stood. */
      readonly copied?: true;
    }
  | {
      readonly c: "format";
      readonly anchor: AnchorId;
      readonly at: LineAt;
      readonly ops: readonly DocOp[];
      /** A table's cells' fills and merges: the row line of each cell its set_table names, in its order. */
      readonly cellsAt?: readonly LineAt[];
      /** A table's look: its cells' paragraphs take it before the save's text, or after it (plan/cut.ts "spaced"). */
      readonly cells?: "first" | "last";
      /** A section's own header or footer is copied before the save's words, which go into the part copied. */
      readonly first?: true;
      /**
       * The style a styles.md line changes through a paragraph this save gives it (diff/styles.ts), or the one a
       * paragraph has after the save that changes its own look, which it follows where that is taken off (looks.ts).
       */
      readonly style?: string;
    };

export const FOLDER_PROBLEM_CODES = [
  "line_unparsed",
  "anchor_unknown",
  "anchor_twice",
  "anchor_dropped",
  "moved",
  "read_only_changed",
  "not_expressible",
  "markup_unclosed",
  "table_shape",
  "no_model_block",
  "outcome_with_changes",
  "edit_failed_open",
  "reapply_displaced",
  "folder_unchanged",
  "claim_invalid",
  "displaced",
  "turn_saved",
  "core",
] as const;
export type FolderProblemCode = (typeof FOLDER_PROBLEM_CODES)[number];
export interface FolderProblem {
  readonly code: FolderProblemCode;
  readonly at: LineAt | null;
  /** core: the core's refusal reason, mapped to the line it came from. */
  readonly reason: RefusalReason | null;
  /** not_expressible: the core's capability, so both arms count under one code. */
  readonly capability: Capability | null;
  /** One sentence: what cannot be saved and why. */
  readonly said: string;
  /** The line as the agent wrote it. */
  readonly wrote: string | null;
  /**
   * The line to write: the agent's line with only the refused part as the base had it; for an atom inside a
   * deleted span, the whole span as the base had it. null only when no line fits, as for a header edit.
   */
  readonly instead: string | null;
}
/** Each change of a refused or partial save: applied, refused by problems[problem], or held with a line it goes with. */
export type ChangeOutcome =
  | { readonly change: number; readonly state: "applied"; readonly ops: readonly OpId[] }
  | { readonly change: number; readonly state: "refused"; readonly problem: number }
  | { readonly change: number; readonly state: "held" };
/** An item or a numbered heading whose number a save changed: its line now, and its number before and after. */
export interface RenumberedItem {
  readonly anchor: AnchorId;
  readonly at: LineAt;
  readonly was: string;
  readonly now: string;
}
/** A state of a table's row left in the colour of another state (diff/states.ts), for the file's faults. */
export interface StateLeft {
  /** The row's first words. */
  readonly row: string;
  /** The state, and the colour it stands in, as RRGGBB. */
  readonly words: string;
  readonly look: string;
  /** What a reader sees, and what to write, each the rest of a sentence. */
  readonly seen: string;
  readonly fix: string;
}

export type FolderNote =
  | {
      readonly note: "folded";
      readonly at: LineAt;
      readonly count: number;
      readonly kinds: readonly FoldKind[];
      /** Tabs typed as such, read as ⇥ (parse/file.ts): no character of the file kept. */
      readonly tabs?: true;
    }
  /** A ↳ line put back: the document's line as body.md prints it, or null for one the agent wrote in no form. */
  | {
      readonly note: "attach_restored";
      readonly at: LineAt;
      readonly was: string | null;
      /** The ↳ line as the agent wrote it, where it changed one rather than took it out. */
      readonly wrote?: string;
      /** The line it stood under, which the agent deleted: the ↳ line goes with its block unless the save keeps it. */
      readonly gone?: AnchorId;
    }
  | {
      readonly note:
        | "anchor_restored"
        | "anchor_twice_repaired"
        | "label_dropped"
        /** A numbered item's line left its number out and said no more: the item keeps its list (diff/relist.ts). */
        | "label_left_out"
        /** A [List Number] or [List Bullet] the document has no such style for, read as an item (diff/relist.ts). */
        | "list_tag_read"
        | "anchor_braces"
        /** A line that ran into the one before it at a ↳ line, read as a line of its own (parse/joined.ts). */
        | "line_apart"
        /** A line between a paragraph and the line of an object it holds, read after both (diff/object-lines.ts). */
        | "past_object"
        /** A line typed over a table of contents a save writes from the headings, or where one of its lines was. */
        | "contents_typed"
        | "moved_as_delete_insert"
        | "row_from_line"
        | "read_only_restored"
        | "last_kept"
        /** The ⟦end of the document⟧ line, left out, was put back: it is the last section's page set-up, no block. */
        | "end_kept"
        /** styles.md's "Set by hand:" line, edited, is ao's own and is written anew from the body (render/styles.ts). */
        | "by_hand_kept"
        /** styles.md's help line or its list of styles on no line, edited: ao's own, written anew (own-lines.ts). */
        | "own_line_kept"
        /** A table's line of styles.md, edited or taken out: ao's own too, and a table's look goes in the body. */
        | "table_line_kept"
        /** The file's properties line taken out of styles.md: written again (diff/properties.ts). */
        | "properties_back"
        /** A link's new words read as a web address other than the one it opens (diff/link-reads.ts). */
        | "link_reads_other"
        /** Words typed over a form's guidance, still in its pale colour as their line writes it (diff/guidance-kept.ts). */
        | "guidance_colour"
        | "table_replaced"
        | "table_look_unset"
        | "caption_kept"
        | "table_face_kept"
        /** The row that repeated on each page went with the save, and the table's line asked nothing of it. */
        | "header_row_gone"
        /** The line's new words had straight quotes the save wrote curly (diff/quotes.ts). */
        | "quotes_typed"
        /** As quotes_typed, with a kind the document holds none of, curly as Word types it (diff/quotes.ts). */
        | "quotes_word"
        /** The save wrote the empty paragraph Word keeps between two tables, beside the new table of this line. */
        | "table_apart"
        /** The save wrote the empty paragraph Word ends a document with after the new table of this line. */
        | "table_last"
        /** The new line under a new table was given the space above that the table's foot would else lack. */
        | "table_spaced"
        /** The empty paragraph between two tables, at its line in the base, stayed though its line was deleted. */
        | "apart_kept"
        /** A table's own line, at its line in the base, stayed though the agent left it out, since rows of it stay. */
        | "table_line_back";
      readonly at: LineAt;
    }
  /** New words took the core's marks. */
  | {
      readonly note: "marks_given";
      readonly at: LineAt;
      readonly words: string;
      readonly marks: readonly Mark[];
    }
  /** The line of a style lines of the file have, taken out of styles.md: written again (diff/styles.ts). */
  | { readonly note: "style_line_back"; readonly at: LineAt; readonly style: string }
  /** A look written to a header's or footer's own style, where the file's is in another (diff/style-waits.ts). */
  | { readonly note: "margin_style"; readonly at: LineAt; readonly which: "header" | "footer" }
  /**
   * What a line asks for that the save left out, though it wrote the rest of the line, as a link (diff/link-check.ts) or
   * a word of a cell's [ ] (parse/cell.ts): why, and what to write.
   */
  | { readonly note: "part_left"; readonly at: LineAt; readonly said: string }
  /** A cell's look that went with its new words, as its table colours them, or did not: what it is (diff/states.ts). */
  | {
      readonly note: "state_look";
      readonly at: LineAt;
      readonly said: string;
      readonly left?: StateLeft | undefined;
    }
  /** A table's ⟦table · …⟧ typed with a count its row lines do not give, and the counts they give (diff/table-tag.ts). */
  | { readonly note: "table_counted"; readonly at: LineAt; readonly words: string }
  /**
   * A number typed in a line's ⟨…⟩ that the document computes, as every one there is: `typed`, and the one the saved
   * line shows, null for none (diff/block.ts).
   */
  | {
      readonly note: "label_computed";
      readonly at: LineAt;
      readonly typed: string;
      readonly now: string | null;
    }
  /** A line this save left pointing at nothing (pointing.ts), where it is now. */
  | (Pointing & { readonly note: "left_pointing"; readonly at: LineAt })
  /** Items that follow one another whose numbers this save changed (session/numbers-moved.ts), or `captions` that do. */
  | {
      readonly note: "renumbered";
      readonly at: LineAt;
      readonly captions?: true | undefined;
      readonly items: readonly RenumberedItem[];
    }
  /** A line typed in another language than the document's, `document`, its words marked in it (diff/passages.ts). */
  | {
      readonly note: "passage_language";
      readonly at: LineAt;
      readonly language: string;
      readonly document: string;
    }
  /** A new line's look words it shows and did not write, where it is now (session/read-lines.ts noteTaken). */
  | {
      readonly note: "look_taken";
      readonly at: LineAt;
      readonly words: readonly string[];
      /** The line as it was written, before the save laid the folder out. */
      readonly wrote?: LineAt;
      /** The nearest line of the document that shows these words. */
      readonly like?: LineAt;
    };
/** Where an operation's line is. A list, not a map, because the result crosses the socket as JSON. */
export interface OpLine {
  readonly op: OpId;
  readonly at: LineAt;
}
/**
 * doc_save's answer. receipts: the core's, one per batch applied. A refusal writes nothing and uses no attempt. A
 * partial save applied the changes that were valid, refused the lines that were not, and judged no claim; one that
 * refused none was held open by the layout notes its pages show, `pages`.
 */
export type SaveResult =
  | {
      readonly outcome: "applied";
      readonly replayed: boolean;
      readonly receipts: readonly Applied[];
      readonly lines: readonly OpLine[];
      readonly finish: FinishResult;
      readonly notes: readonly FolderNote[];
      readonly rewritten: readonly LineAt[];
    }
  | {
      readonly outcome: "partial";
      readonly receipts: readonly Applied[];
      readonly lines: readonly OpLine[];
      /** Every change of the save: applied, refused by problems[problem], or held with a refused line it goes with. */
      readonly changes: readonly ChangeOutcome[];
      readonly problems: readonly FolderProblem[];
      readonly notes: readonly FolderNote[];
      readonly rewritten: readonly LineAt[];
      readonly attemptUsed: false;
      /** pages.md's notes this turn made, which held the save open. */
      readonly pages?: readonly string[];
    }
  | {
      readonly outcome: "refused";
      readonly written: false;
      readonly changes: readonly ChangeOutcome[];
      readonly problems: readonly FolderProblem[];
      readonly attemptUsed: false;
    };
export const LineAtSchema: Schema<LineAt> = z.strictObject({
  file: z.string(),
  line: z.number().int().min(1),
});
export const FolderProblemCodeSchema: Schema<FolderProblemCode> = z.enum(FOLDER_PROBLEM_CODES);
export const FolderProblemSchema: Schema<FolderProblem> = z.strictObject({
  code: FolderProblemCodeSchema,
  at: z.nullable(LineAtSchema),
  reason: z.nullable(RefusalReasonSchema),
  capability: z.nullable(CapabilitySchema),
  said: z.string(),
  wrote: z.nullable(z.string()),
  instead: z.nullable(z.string()),
});
const change = z.number().int().min(0);
export const ChangeOutcomeSchema: Schema<ChangeOutcome> = z.union([
  z.strictObject({ change, state: z.literal("applied"), ops: z.array(OpIdSchema) }),
  z.strictObject({ change, state: z.literal("refused"), problem: z.number().int().min(0) }),
  z.strictObject({ change, state: z.literal("held") }),
]);
const StateLeftSchema: Schema<StateLeft> = z.strictObject({
  row: z.string(),
  words: z.string(),
  look: z.string(),
  seen: z.string(),
  fix: z.string(),
});

export const FolderNoteSchema: Schema<FolderNote> = z.union([
  z.strictObject({
    note: z.literal("folded"),
    at: LineAtSchema,
    count: z.number().int().min(1),
    kinds: z.array(FoldKindSchema),
    tabs: opt(z.literal(true)),
  }),
  z.strictObject({
    note: z.literal("attach_restored"),
    at: LineAtSchema,
    was: z.nullable(z.string()),
    wrote: opt(z.string()),
    gone: opt(AnchorIdSchema),
  }),
  z.strictObject({
    note: z.enum([
      "anchor_restored",
      "anchor_twice_repaired",
      "label_dropped",
      "label_left_out",
      "list_tag_read",
      "anchor_braces",
      "line_apart",
      "past_object",
      "contents_typed",
      "moved_as_delete_insert",
      "row_from_line",
      "read_only_restored",
      "last_kept",
      "end_kept",
      "by_hand_kept",
      "own_line_kept",
      "table_line_kept",
      "properties_back",
      "link_reads_other",
      "guidance_colour",
      "table_replaced",
      "table_look_unset",
      "caption_kept",
      "table_face_kept",
      "header_row_gone",
      "quotes_typed",
      "quotes_word",
      "table_apart",
      "table_last",
      "table_spaced",
      "apart_kept",
      "table_line_back",
    ]),
    at: LineAtSchema,
  }),
  z.strictObject({
    note: z.literal("marks_given"),
    at: LineAtSchema,
    words: z.string(),
    marks: z.array(MarkSchema),
  }),
  z.strictObject({
    note: z.literal("left_pointing"),
    at: LineAtSchema,
    anchor: AnchorIdSchema,
    what: z.enum(POINTING_KINDS),
    count: z.number().int().min(1),
    of: z.number().int().min(1),
    to: z.exactOptional(z.array(z.string())),
  }),
  z.strictObject({ note: z.literal("style_line_back"), at: LineAtSchema, style: z.string() }),
  z.strictObject({
    note: z.literal("margin_style"),
    at: LineAtSchema,
    which: z.enum(["header", "footer"]),
  }),
  z.strictObject({ note: z.literal("part_left"), at: LineAtSchema, said: z.string() }),
  z.strictObject({
    note: z.literal("state_look"),
    at: LineAtSchema,
    said: z.string(),
    left: z.optional(StateLeftSchema),
  }),
  z.strictObject({ note: z.literal("table_counted"), at: LineAtSchema, words: z.string() }),
  z.strictObject({
    note: z.literal("label_computed"),
    at: LineAtSchema,
    typed: z.string(),
    now: z.nullable(z.string()),
  }),
  z.strictObject({
    note: z.literal("renumbered"),
    at: LineAtSchema,
    captions: z.optional(z.literal(true)),
    items: z.array(
      z.strictObject({
        anchor: AnchorIdSchema,
        at: LineAtSchema,
        was: z.string(),
        now: z.string(),
      }),
    ),
  }),
  z.strictObject({
    note: z.literal("passage_language"),
    at: LineAtSchema,
    language: z.string(),
    document: z.string(),
  }),
  z.strictObject({
    note: z.literal("look_taken"),
    at: LineAtSchema,
    words: z.array(z.string()),
    wrote: opt(LineAtSchema),
    like: opt(LineAtSchema),
  }),
]);
export const SaveResultSchema: Schema<SaveResult> = z.union([
  z.strictObject({
    outcome: z.literal("applied"),
    replayed: z.boolean(),
    receipts: z.array(AppliedSchema),
    lines: z.array(z.strictObject({ op: OpIdSchema, at: LineAtSchema })),
    finish: FinishResultSchema,
    notes: z.array(FolderNoteSchema),
    rewritten: z.array(LineAtSchema),
  }),
  z.strictObject({
    outcome: z.literal("partial"),
    receipts: z.array(AppliedSchema),
    lines: z.array(z.strictObject({ op: OpIdSchema, at: LineAtSchema })),
    changes: z.array(ChangeOutcomeSchema),
    problems: z.array(FolderProblemSchema),
    notes: z.array(FolderNoteSchema),
    rewritten: z.array(LineAtSchema),
    attemptUsed: z.literal(false),
    pages: opt(z.array(z.string())),
  }),
  z.strictObject({
    outcome: z.literal("refused"),
    written: z.literal(false),
    changes: z.array(ChangeOutcomeSchema),
    problems: z.array(FolderProblemSchema),
    attemptUsed: z.literal(false),
  }),
]);
