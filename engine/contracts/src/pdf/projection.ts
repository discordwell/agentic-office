// One projection value of a PDF, from which the `fb` view and the plain control are rendered, so the tools, the
// CLI and the tests cannot drift apart. @agentic-office/contracts/pdf-view renders it. Both renderings print the same
// facts, anchors, values and page blocks; they differ only in labels and sections.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import {
  NOTE_INKS,
  type AnchorId,
  type DraftRev,
  type FileId,
  type NoteInk,
  type Rect,
} from "@agentic-office/types";
import { PersonChangeNoteSchema, type PersonChangeNote } from "../projection.ts";
import { AnchorIdSchema, DraftRevSchema, FileIdSchema, opt } from "../schemas.ts";
import { PlaceViewSchema, type PlaceView } from "./place-view.ts";
import { StampViewSchema, type StampView } from "./stamp-view.ts";
import {
  PdfFindInputSchema,
  PdfReadInputSchema,
  PdfRenderInputSchema,
  type PdfFindInput,
  type PdfReadInput,
  type PdfRenderInput,
} from "../tools/pdf-inputs.ts";
import {
  NoteKindSchema,
  PdfHiddenFactSchema,
  type CaretPoint,
  type NoteKind,
  type PdfHiddenFact,
} from "./model-facts.ts";
import {
  ChoiceOptionSchema,
  FieldLabelSchema,
  PdfBlockKindSchema,
  PdfTextKindSchema,
  RectSchema,
  type ChoiceOption,
  type FieldLabel,
  type PdfBlockKind,
  type PdfTextKind,
} from "./model-values.ts";

/** Set by the arm file through DocPolicy.pdfView, never by the model. */
export interface PdfViewSwitches {
  /** plain: arm pdf-plain. */
  readonly view: "fb" | "plain";
  /** with_form: arm pdf-image, a marked image of each page with fields beside the first form read. */
  readonly images: "on_request" | "with_form";
}
export interface PdfProjection {
  /** The read this window answers: a whole read, one part, or some pages, which the text lays out differently. */
  readonly read: PdfReadInput;
  readonly facts: PdfFacts;
  readonly form: FormView | null;
  readonly pages: readonly PageView[];
  readonly notes: readonly NoteLine[];
  readonly footer: PdfFooter;
}
/** The facts header: what decides what any write may do. */
export interface PdfFacts {
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  readonly pageCount: number;
  /** "Letter portrait; pages 7 and 8 landscape" */
  readonly sizes: string;
  readonly writeMode: "append" | "read_only";
  /** Whether a page delete writes the file again; false on a signed file, where it is refused. */
  readonly compacts: boolean;
  readonly readOnlyWhy: string | null;
  /** "real: 1-10, 13-18", "scanned: 11-12", "blank: 6", in the order of the file's pages. */
  readonly text: readonly { readonly kind: PdfTextKind | "blank"; readonly pages: string }[];
  /** Each signature's line, and the families it allows and forbids in a person's words. */
  readonly signatures: readonly {
    readonly line: string;
    readonly allows: readonly string[];
    readonly forbids: readonly string[];
  }[];
  readonly form: {
    readonly fields: number;
    /** "11 text, 1 checkbox, 1 radio group, 1 list, 1 drop-down, 2 signatures" */
    readonly byKind: string;
    readonly requiredEmpty: number;
    readonly calculated: { readonly here: number; readonly script: number };
    readonly secondLayer: "none" | { readonly bound: number; readonly of: number } | "dynamic";
  } | null;
  /** Notes, bookmarks, attachments, tags, encryption, scripts, earlier revisions, linearized, PDF/A. */
  readonly also: readonly string[];
  readonly hidden: readonly PdfHiddenFact[];
  /** The first words a page holds in white, drawn invisible or past its edge; not given where no page holds any. */
  readonly unseen?: readonly {
    readonly page: number;
    readonly fact: "white_text" | "invisible_text" | "text_outside_crop";
    readonly text: string;
  }[];
  readonly kept: readonly string[];
  readonly changedSinceBase: readonly PersonChangeNote[];
}
export interface FormView {
  readonly sections: readonly {
    readonly page: number;
    readonly title: string | null;
    readonly fields: readonly FieldLine[];
  }[];
  readonly complete: boolean;
}
/**
 * One field as both views print it. fullName, states and rect are the plain control's, in place of label, section and
 * button words. rect: null when the field has more than one widget, as a radio group does.
 */
export interface FieldLine {
  readonly anchor: AnchorId;
  readonly fullName: string;
  readonly label: FieldLabel;
  /** "text", "text, 2 lines", "text in 5 boxes", "checkbox", "one of (buttons)", "signature" */
  readonly kind: string;
  /** "required", "read-only", "format 99-999-999", "sum of 7a and 7b" (fb) or "sum of {a6w1gk} and {b7b2nq}" (plain) */
  readonly facts: readonly string[];
  readonly choices: readonly ChoiceOption[];
  /** The value as the field shows it under its format: "$1,240.00", "checked", "none chosen", "empty". */
  readonly shown: string;
  /** A typed text of several lines, with its line breaks, each of which `shown` prints as " / "; absent for any other value. A box of several lines whose text has a backslash before an n gives it here too. */
  readonly text?: string;
  readonly states: readonly string[];
  readonly page: number;
  readonly rect: Rect | null;
}
export interface PageView {
  /** Its line's in page-order.md; absent from a view that names no pages. */
  readonly anchor?: AnchorId;
  readonly page: number;
  readonly label: string | null;
  readonly size: string;
  readonly text: PdfTextKind;
  readonly blank: boolean;
  /**
   * On a page with no words, the bytes its drawing takes in the file and the filters its pictures are stored with:
   * of pages stored alike, one with less on it takes fewer. Absent on a page with words.
   */
  readonly stored?: { readonly bytes: number; readonly as: string };
  readonly tagged: boolean;
  readonly fields: number;
  readonly notes: number;
  readonly firstLine: string | null;
  /**
   * Each black box the page's content draws: its anchor, which a note can be put on, and in words where it sits, what
   * it is over and the line nearest it.
   */
  readonly boxes: readonly { readonly anchor: AnchorId; readonly words: string }[];
  /** The empty places it prints for answers, on a file with no form fields; absent when it has none. */
  readonly places?: readonly PlaceView[];
  /** The stamps printed as part of its content, each one line of text; absent when it has none. */
  readonly stamps?: readonly StampView[];
  readonly blocks: readonly {
    readonly anchor: AnchorId;
    readonly kind: PdfBlockKind;
    /** The structure element's type when tagged: "H1", "P". */
    readonly tag: string | null;
    /** A fifth of the page (top, upper, middle, lower, bottom), or two joined by " to ": "top to lower". */
    readonly place: string;
    readonly table: { readonly rows: number; readonly columns: number } | null;
    readonly text: string;
    readonly fields: number;
    /** Character spans of `text` under a later opaque fill or image. */
    readonly covered: readonly { readonly from: number; readonly to: number }[];
  }[];
}
export interface NoteLine {
  readonly anchor: AnchorId;
  readonly page: number;
  readonly kind: NoteKind;
  readonly author: string | null;
  readonly date: string | null;
  readonly on: string | null;
  /**
   * Where a note on no words, field or box stands, but a reply: the words of the line it is level with, null for none,
   * and how far down its page, in percent.
   */
  readonly place: { readonly level: string | null; readonly percent: number } | null;
  /** The field whose box the note sits on, as the form view names it. */
  readonly field: { readonly anchor: AnchorId; readonly name: string } | null;
  readonly text: string | null;
  readonly replyTo: AnchorId | null;
  /** NoteModel.group and NoteModel.point. */
  readonly group: boolean;
  readonly point: CaretPoint | null;
  /** Written by these tools, in any session (NoteModel.ours). */
  readonly ours: boolean;
  /** The black box a note of ours is about, as its /NM names it. */
  readonly box: AnchorId | null;
  /** A note of ours that marks the place just after its words, as its /NM says. */
  readonly after: boolean;
  /** The ink a note of ours is drawn in, null for its kind's own colour (NoteModel.ink). */
  readonly ink: NoteInk | null;
}
/** The END line's facts: complete, or the read that prints the rest. */
export interface PdfFooter {
  readonly complete: boolean;
  readonly fields: { readonly shown: number; readonly of: number } | null;
  /** The pages whose lines or blocks the window prints; null when it prints none, as a form window. */
  readonly pages: { readonly first: number; readonly last: number; readonly of: number } | null;
  /** A page too long for one window, shown up to `after`; `next` reads on from the unit after it. */
  readonly cut: { readonly page: number; readonly after: AnchorId } | null;
  readonly next: PdfReadInput | null;
}
export type PdfFindHit =
  | {
      readonly hit: "text";
      readonly page: number;
      readonly block: AnchorId;
      readonly occurrence: number;
      readonly of: number;
      readonly line: string;
      readonly match: { readonly from: number; readonly to: number };
      /** fb: the fields whose printed label the matched words are, which fb prints in the form; block is the form area. */
      readonly labels: readonly AnchorId[];
      /** The page holds text under a later opaque fill or image, so the hit may be such text. */
      readonly covered: boolean;
    }
  /** section: the field's section title in fb, so two hits read apart from the list alone; null in plain. */
  | { readonly hit: "field"; readonly line: FieldLine; readonly section: string | null }
  | { readonly hit: "note"; readonly line: NoteLine };
/** pdf.find's result. notSearched: scanned pages, so zero hits never reads as absence there. */
export interface PdfFindOutput {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly query: string;
  readonly total: number;
  readonly pagesWithHits: number;
  readonly notSearched: readonly number[];
  readonly hits: readonly PdfFindHit[];
  /** The call that finds the hits after the last shown, by the pages after it; null when every hit is shown. */
  readonly next: PdfFindInput | null;
}
/** pdf.render's result. Marks are outlines with a label, never fills; name: the label in fb, the full name in plain. */
export interface PdfRenderOutput {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly pages: readonly {
    readonly page: number;
    readonly png: Uint8Array;
    readonly px: { readonly w: number; readonly h: number };
    readonly imageTokens: number;
    readonly marks: readonly {
      readonly anchor: AnchorId;
      readonly kind: "field" | "note" | "block" | "mark";
      readonly rect: Rect;
      readonly name: string | null;
    }[];
    readonly substituted: readonly string[];
  }[];
  /** The render of the asked pages after the first four, which one call draws at most. */
  readonly next: PdfRenderInput | null;
}

const n = z.number().int().min(0);
const page = z.number().int().min(1);
const span = z.strictObject({ from: n, to: n });
export const PdfViewSwitchesSchema: Schema<PdfViewSwitches> = z.strictObject({
  view: z.enum(["fb", "plain"]),
  images: z.enum(["on_request", "with_form"]),
});
export const FieldLineSchema: Schema<FieldLine> = z.strictObject({
  anchor: AnchorIdSchema,
  fullName: z.string(),
  label: FieldLabelSchema,
  kind: z.string(),
  facts: z.array(z.string()),
  choices: z.array(ChoiceOptionSchema),
  shown: z.string(),
  states: z.array(z.string()),
  page,
  rect: z.nullable(RectSchema),
});
export const NoteLineSchema: Schema<NoteLine> = z.strictObject({
  anchor: AnchorIdSchema,
  page,
  kind: NoteKindSchema,
  author: z.nullable(z.string()),
  date: z.nullable(z.string()),
  on: z.nullable(z.string()),
  place: z.nullable(z.strictObject({ level: z.nullable(z.string()), percent: n })),
  field: z.nullable(z.strictObject({ anchor: AnchorIdSchema, name: z.string() })),
  text: z.nullable(z.string()),
  replyTo: z.nullable(AnchorIdSchema),
  group: z.boolean(),
  point: z.nullable(z.strictObject({ before: z.string(), after: z.string() })),
  ours: z.boolean(),
  box: z.nullable(AnchorIdSchema),
  after: z.boolean(),
  ink: z.nullable(z.enum(NOTE_INKS)),
});
const PdfFactsSchema: Schema<PdfFacts> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  draft: DraftRevSchema,
  pageCount: page,
  sizes: z.string(),
  writeMode: z.enum(["append", "read_only"]),
  compacts: z.boolean(),
  readOnlyWhy: z.nullable(z.string()),
  text: z.array(
    z.strictObject({
      kind: z.union([PdfTextKindSchema, z.literal("blank")]),
      pages: z.string(),
    }),
  ),
  signatures: z.array(
    z.strictObject({
      line: z.string(),
      allows: z.array(z.string()),
      forbids: z.array(z.string()),
    }),
  ),
  form: z.nullable(
    z.strictObject({
      fields: n,
      byKind: z.string(),
      requiredEmpty: n,
      calculated: z.strictObject({ here: n, script: n }),
      secondLayer: z.union([
        z.literal("none"),
        z.literal("dynamic"),
        z.strictObject({ bound: n, of: n }),
      ]),
    }),
  ),
  also: z.array(z.string()),
  hidden: z.array(PdfHiddenFactSchema),
  unseen: opt(
    z.array(
      z.strictObject({
        page,
        fact: z.enum(["white_text", "invisible_text", "text_outside_crop"]),
        text: z.string(),
      }),
    ),
  ),
  kept: z.array(z.string()),
  changedSinceBase: z.array(PersonChangeNoteSchema),
});
const PageViewSchema: Schema<PageView> = z.strictObject({
  anchor: opt(AnchorIdSchema),
  page,
  label: z.nullable(z.string()),
  size: z.string(),
  text: PdfTextKindSchema,
  blank: z.boolean(),
  stored: opt(z.strictObject({ bytes: n, as: z.string() })),
  tagged: z.boolean(),
  fields: n,
  notes: n,
  firstLine: z.nullable(z.string()),
  boxes: z.array(z.strictObject({ anchor: AnchorIdSchema, words: z.string() })),
  places: opt(z.array(PlaceViewSchema)),
  stamps: opt(z.array(StampViewSchema)),
  blocks: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      kind: PdfBlockKindSchema,
      tag: z.nullable(z.string()),
      place: z.string(),
      table: z.nullable(z.strictObject({ rows: page, columns: page })),
      text: z.string(),
      fields: n,
      covered: z.array(span),
    }),
  ),
});
export const PdfProjectionSchema: Schema<PdfProjection> = z.strictObject({
  read: PdfReadInputSchema,
  facts: PdfFactsSchema,
  form: z.nullable(
    z.strictObject({
      sections: z.array(
        z.strictObject({ page, title: z.nullable(z.string()), fields: z.array(FieldLineSchema) }),
      ),
      complete: z.boolean(),
    }),
  ),
  pages: z.array(PageViewSchema),
  notes: z.array(NoteLineSchema),
  footer: z.strictObject({
    complete: z.boolean(),
    fields: z.nullable(z.strictObject({ shown: n, of: n })),
    pages: z.nullable(z.strictObject({ first: page, last: page, of: page })),
    cut: z.nullable(z.strictObject({ page, after: AnchorIdSchema })),
    next: z.nullable(PdfReadInputSchema),
  }),
});
export const PdfFindOutputSchema: Schema<PdfFindOutput> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  query: z.string(),
  total: n,
  pagesWithHits: n,
  notSearched: z.array(page),
  hits: z.array(
    z.union([
      z.strictObject({
        hit: z.literal("text"),
        page,
        block: AnchorIdSchema,
        occurrence: page,
        of: page,
        line: z.string(),
        match: span,
        labels: z.array(AnchorIdSchema),
        covered: z.boolean(),
      }),
      z.strictObject({
        hit: z.literal("field"),
        line: FieldLineSchema,
        section: z.nullable(z.string()),
      }),
      z.strictObject({ hit: z.literal("note"), line: NoteLineSchema }),
    ]),
  ),
  next: z.nullable(PdfFindInputSchema),
});
export const PdfRenderOutputSchema: Schema<PdfRenderOutput> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  pages: z
    .array(
      z.strictObject({
        page,
        png: z.instanceof(Uint8Array),
        px: z.strictObject({ w: page, h: page }),
        imageTokens: n,
        marks: z.array(
          z.strictObject({
            anchor: AnchorIdSchema,
            kind: z.enum(["field", "note", "block", "mark"]),
            rect: RectSchema,
            name: z.nullable(z.string()),
          }),
        ),
        substituted: z.array(z.string()),
      }),
    )
    .max(4),
  next: z.nullable(PdfRenderInputSchema),
});
