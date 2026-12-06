// The nine PDF tools' wire schemas: each one flat object at the root with no root combinator, so every model API
// accepts it. Unknown fields are refused here. A field's arm variants are named for their arm: pdf-label's
// fill takes `label`, and pdf-plain's find has no `label` query.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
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
 * One note per item: `note` with `field` or `at` adds one, as an icon, or with `printed` as text in a box on the page;
 * `change` with `note` and `expect` changes one of ours; `remove` with `expect` removes one. `reply` with `note`
 * answers a note in its thread. It adds no highlight.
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
  /** A place on a page with no words to quote, as a scan has none: its page and how far down, 0 the top, 1 the foot. */
  readonly spot?: { readonly page: string; readonly down: number };
  readonly printed?: boolean;
  readonly change?: string;
  readonly remove?: string;
  /** A note's anchor, which `note` answers in its thread, at its place. */
  readonly reply?: string;
  readonly expect?: string;
}
export interface PdfAnnotateInput {
  readonly doc?: string;
  readonly base: number;
  readonly note?: string;
  readonly items: readonly PdfAnnotateItem[];
}
export interface PdfPagesInput {
  readonly doc?: string;
  readonly base: number;
  readonly note?: string;
  readonly ops: readonly {
    readonly rotate?: string;
    readonly by?: 90 | 180 | 270 | -90;
    readonly move?: string;
    readonly delete?: string;
    readonly expect?: string | readonly string[];
    readonly insert?: { readonly doc: string; readonly pages?: string; readonly prefix?: string };
    readonly before?: string;
    readonly after?: string;
    readonly bookmark?: {
      readonly add?: string;
      readonly page?: string;
      readonly rename?: string;
      readonly to?: string;
      readonly remove?: string;
      readonly expect?: string;
    };
  }[];
}
export interface PdfAssembleInput {
  readonly to: string;
  readonly from: readonly {
    readonly doc?: string;
    readonly base?: number;
    readonly pages?: string;
    readonly prefix?: string;
  }[];
}
export interface PdfRedactInput {
  readonly doc?: string;
  readonly base: number;
  readonly withdraw?: readonly string[];
  readonly mark?: readonly {
    readonly text?: QuoteInput;
    readonly area?: {
      readonly page: string;
      readonly box: readonly [number, number, number, number];
    };
    readonly field?: string;
    readonly note?: string;
    readonly page?: string;
    readonly property?: string;
    readonly attachment?: string;
    readonly reason?: string;
  }[];
}
export interface PdfFixInput {
  readonly doc?: string;
  readonly base: number;
  readonly fixes: readonly { readonly quote: QuoteInput; readonly to: string }[];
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
        spot: opt(z.strictObject({ page: pages, down: z.number().min(0).max(1) })),
        printed: opt(z.boolean()),
        change: opt(anchor),
        remove: opt(anchor),
        reply: opt(anchor),
        expect: opt(z.string()),
      }),
    )
    .min(1),
});
export const PdfPagesInputSchema: Schema<PdfPagesInput> = z.strictObject({
  doc,
  base,
  note,
  ops: z
    .array(
      z.strictObject({
        rotate: opt(pages),
        by: opt(z.union([z.literal(90), z.literal(180), z.literal(270), z.literal(-90)])),
        move: opt(pages),
        delete: opt(pages),
        expect: opt(z.union([z.string(), z.array(z.string())])),
        insert: opt(z.strictObject({ doc: z.string().min(1), pages: opt(pages), prefix: word })),
        before: opt(pages),
        after: opt(pages),
        bookmark: opt(
          z.strictObject({
            add: word,
            page: opt(pages),
            rename: opt(anchor),
            to: word,
            remove: opt(anchor),
            expect: opt(z.string()),
          }),
        ),
      }),
    )
    .min(1),
});
export const PdfAssembleInputSchema: Schema<PdfAssembleInput> = z.strictObject({
  to: z.string().min(1),
  from: z.array(z.strictObject({ doc, base: opt(base), pages: opt(pages), prefix: word })).min(1),
});
const box = z.tuple([z.number(), z.number(), z.number(), z.number()]);
export const PdfRedactInputSchema: Schema<PdfRedactInput> = z.strictObject({
  doc,
  base,
  withdraw: opt(z.array(anchor).min(1)),
  mark: opt(
    z
      .array(
        z.strictObject({
          text: quote,
          area: opt(z.strictObject({ page: pages, box })),
          field: opt(anchor),
          note: opt(anchor),
          page: opt(pages),
          property: word,
          attachment: word,
          reason: opt(z.string()),
        }),
      )
      .min(1),
  ),
});
export const PdfFixInputSchema: Schema<PdfFixInput> = z.strictObject({
  doc,
  base,
  fixes: z.array(z.strictObject({ quote: QuoteInputSchema, to: z.string() })).min(1),
  note,
});
