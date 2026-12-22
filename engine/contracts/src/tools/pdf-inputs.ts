// The six PDF tools' wire schemas: each one flat object at the root with no root combinator, so every model API
// accepts it. Unknown fields are refused here. A field's arm variants are named for their arm: pdf-label's
// fill takes `label`, and pdf-plain's find has no `label` query.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import {
  NOTE_INKS,
  STAMP_PLACES,
  type BlankPage,
  type NoteInk,
  type NoteMark,
  type PrintSettings,
  type StampAt,
} from "@agentic-office/types";
import { BlankPageSchema } from "../pdf/ops.ts";
import { PrintSettingsSchema } from "../pdf/print.ts";
import { opt } from "../schemas.ts";

export interface PdfReadInput {
  readonly doc?: string;
  /** "pages" is one line a page; "blocks" the pages' text blocks and notes, as a whole read goes on after its form. */
  readonly part?: "facts" | "form" | "pages" | "blocks" | "notes";
  /** "3-5": those pages' blocks, fields and notes; with `part`, that part of those pages. */
  readonly pages?: string;
  /**
   * The anchor of the first unit an END line names: with `pages`, a field, block or note on the read's first page,
   * the read goes on from it; alone, a field, a whole read's form goes on from it.
   */
  readonly from?: string;
}
/** Exactly one kind of query; matchCase goes with text and anyText. */
export interface PdfFindQuery {
  readonly text?: string;
  readonly anyText?: readonly string[];
  readonly label?: string;
  readonly value?: string;
  readonly empty?: "required" | "any";
  readonly note?: string;
  readonly hidden?: boolean;
  readonly matchCase?: boolean;
}
export interface PdfFindInput {
  readonly doc?: string;
  readonly pages?: string;
  readonly limit?: number;
  readonly query: PdfFindQuery;
}
export interface PdfRenderInput {
  readonly doc?: string;
  readonly pages: string;
  readonly marks?: "fields" | "notes" | "blocks" | "marks" | "none";
  readonly fields?: readonly string[];
  readonly width?: number;
}
export type PdfFillValue = string | number | boolean | readonly string[] | null;
/** label: arm pdf-label only, in place of field. */
export interface PdfFillItem {
  readonly field?: string;
  readonly label?: string;
  readonly value: PdfFillValue;
  readonly expect?: string | number | boolean;
}
export interface PdfFillInput {
  readonly doc?: string;
  readonly base: number;
  readonly fields: readonly PdfFillItem[];
  readonly note?: string;
}
export interface QuoteInput {
  readonly text: string;
  readonly page?: string;
  readonly block?: string;
  readonly occurrence?: number;
  readonly every?: boolean;
}
/**
 * One note per item: `note` with `field` or `at` adds one, as an icon, with `at` and `mark` as a highlight or an
 * underline of the quoted words, or with `printed` as text in a box on the page; `change` with `note` and `expect`
 * changes one of ours; `remove` with `expect` removes one. `reply` with `note` answers a note in its thread. `stamp`
 * alone prints a line of text on pages as part of them; `unstamp` alone takes out one the file has.
 */
export interface PdfAnnotateItem {
  readonly note?: string;
  /** A field's anchor, another note's or a black box's, which a new note goes beside. */
  readonly field?: string;
  readonly at?: QuoteInput;
  /**
   * With `at`: the note marks the place just after the quoted words, where words were taken out or go in, with an
   * insert icon there; between their line and the next when they end it.
   */
  readonly after?: boolean;
  /** With `at`: the quoted words are highlighted or underlined, the note's text on that mark, in place of an icon. */
  readonly mark?: NoteMark;
  /** With `at`: the note stands near the page's right edge, level with the line the words are on, and marks no words. */
  readonly level?: boolean;
  /** A place on a page with no words to quote, as a scan has none: its page and how far down, 0 the top, 1 the foot. */
  readonly spot?: { readonly page: string; readonly down: number };
  readonly printed?: boolean;
  /**
   * The colour a printed note's text prints in, red when none, or a mark's or an icon's, its kind's own colour when
   * none; with `change`, the note's new colour. One colour for each finding, person or action.
   */
  readonly ink?: NoteInk;
  readonly change?: string;
  readonly remove?: string;
  /** A note's anchor, which `note` answers in its thread, at its place. */
  readonly reply?: string;
  readonly expect?: string;
  /** A line of text printed on pages as part of their content; `unstamp` takes out one the file has. */
  readonly stamp?: PdfStampInput;
  readonly unstamp?: PdfStampInput;
}
/**
 * pages: "all", "3", "7-10" or "1,4,7-9"; numbered: the number `text` ends with counts up one a page; size in points.
 */
export interface PdfStampInput {
  readonly text: string;
  readonly pages: string;
  readonly at: StampAt;
  readonly numbered?: boolean;
  readonly size?: number;
}
export interface PdfAnnotateInput {
  readonly doc?: string;
  readonly base: number;
  readonly note?: string;
  readonly items: readonly PdfAnnotateItem[];
}

/**
 * One page of a page list's result, in order: page `page` of the file, or with `file` of the attached file of that
 * name, turned clockwise by `turn` degrees on top of the turn it has. A Word file, workbook or deck is `drawn` as
 * PDF pages with those print settings first, and `page` is a page of the drawing.
 */
export interface PdfTakenPage {
  readonly page: number;
  readonly file?: string;
  readonly turn?: 0 | 90 | 180 | 270;
  readonly drawn?: PrintSettings;
}
/** One page of a page list's result: a page taken, or a new one with nothing on it. */
export type PdfPagesItem = PdfTakenPage | { readonly blank: BlankPage };
/** pdf.pages: the whole list of the file's pages after the write, in order; the file is written whole. */
export interface PdfPagesInput {
  readonly doc?: string;
  readonly base: number;
  readonly pages: readonly PdfPagesItem[];
  readonly note?: string;
}
const doc = opt(z.string());
const base = z.number().int().min(0);
const note = opt(z.string());
const pages = z.string().min(1);
const anchor = z.string().min(1);
const word = opt(z.string().min(1));
export const PdfReadInputSchema: Schema<PdfReadInput> = z.strictObject({
  doc,
  part: opt(z.enum(["facts", "form", "pages", "blocks", "notes"])),
  pages: opt(pages),
  from: opt(anchor),
});
const QUERY_KINDS = ["text", "anyText", "label", "value", "empty", "note", "hidden"] as const;
const queryFields = {
  text: word,
  anyText: opt(z.array(z.string().min(1)).min(1).max(100)),
  value: word,
  empty: opt(z.enum(["required", "any"])),
  note: word,
  hidden: opt(z.literal(true)),
  matchCase: opt(z.boolean()),
};
const oneKind = (q: object): boolean =>
  Object.keys(q).filter((k) => (QUERY_KINDS as readonly string[]).includes(k)).length === 1;
const ONE_KIND = { message: `give exactly one of ${QUERY_KINDS.join(", ")}` };
export const PdfFindQuerySchema: Schema<PdfFindQuery> = z
  .strictObject({ ...queryFields, label: word })
  .refine(oneKind, ONE_KIND);
const findFields = {
  doc,
  pages: opt(pages),
  limit: opt(z.number().int().min(1).max(500)),
};
export const PdfFindInputSchema: Schema<PdfFindInput> = z.strictObject({
  ...findFields,
  query: PdfFindQuerySchema,
});
/** pdf-plain: the plain arm reaches no label through any tool. */
export const PdfFindInputNoLabelSchema: Schema<PdfFindInput> = z.strictObject({
  ...findFields,
  query: z.strictObject(queryFields).refine(oneKind, ONE_KIND),
});
export const PdfRenderInputSchema: Schema<PdfRenderInput> = z.strictObject({
  doc,
  pages,
  marks: opt(z.enum(["fields", "notes", "blocks", "marks", "none"])),
  fields: opt(z.array(anchor).min(1)),
  width: opt(z.number().int().min(200).max(1568)),
});
const value = z.union([z.string(), z.number(), z.boolean(), z.array(z.string()), z.null()]);
const expect = opt(z.union([z.string(), z.number(), z.boolean()]));
export const PdfFillInputSchema: Schema<PdfFillInput> = z.strictObject({
  doc,
  base,
  fields: z.array(z.strictObject({ field: anchor, value, expect })).min(1),
  note,
});
/** pdf-label (T1): each item names its field by `field` or by `label`, the printed words, never both. */
export const PdfFillInputByLabelSchema: Schema<PdfFillInput> = z.strictObject({
  doc,
  base,
  fields: z
    .array(
      z
        .strictObject({ field: opt(anchor), label: word, value, expect })
        .refine((i) => (i.field === undefined) !== (i.label === undefined), {
          message: "give `field` or `label`",
        }),
    )
    .min(1),
  note,
});
export const QuoteInputSchema: Schema<QuoteInput> = z.strictObject({
  text: z.string().min(1),
  page: opt(pages),
  block: opt(anchor),
  occurrence: opt(z.number().int().min(1)),
  every: opt(z.boolean()),
});
const quote = opt(QuoteInputSchema);
const stampInput = opt(
  z.strictObject({
    text: z.string().min(1),
    pages,
    at: z.enum(STAMP_PLACES),
    numbered: opt(z.boolean()),
    // A stamp prints at 4 to 72 pt (core/pdf/stamp/resolve.ts); another tool's, which an unstamp names, at any size.
    size: opt(z.number().positive()),
  }),
);
export const PdfAnnotateInputSchema: Schema<PdfAnnotateInput> = z.strictObject({
  doc,
  base,
  note,
  items: z
    .array(
      z.strictObject({
        note: word,
        field: opt(anchor),
        at: quote,
        after: opt(z.boolean()),
        mark: opt(z.enum(["highlight", "underline"])),
        level: opt(z.boolean()),
        spot: opt(z.strictObject({ page: pages, down: z.number().min(0).max(1) })),
        printed: opt(z.boolean()),
        ink: opt(z.enum(NOTE_INKS)),
        change: opt(anchor),
        remove: opt(anchor),
        reply: opt(anchor),
        expect: opt(z.string()),
        stamp: stampInput,
        unstamp: stampInput,
      }),
    )
    .min(1),
});
export const PdfPagesInputSchema: Schema<PdfPagesInput> = z.strictObject({
  doc,
  base,
  note,
  pages: z
    .array(
      z.union([
        z.strictObject({ blank: BlankPageSchema }),
        z.strictObject({
          page: z.number().int().min(1),
          file: opt(z.string().min(1)),
          turn: opt(z.union([z.literal(0), z.literal(90), z.literal(180), z.literal(270)])),
          drawn: opt(PrintSettingsSchema),
        }),
      ]),
    )
    .min(1),
});
