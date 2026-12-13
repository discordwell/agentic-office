// The schemas of PdfOp, whose types are in @agentic-office/types (types/src/pdf.ts), and of the values an op
// names. The batch, its key and the proposal entry are in batch.ts.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import {
  NOTE_INKS,
  STAMP_PLACES,
  type CharRun,
  type FillValue,
  type MarkTarget,
  type PageSpan,
  type PagePlace,
  type PdfOp,
  type StampAt,
  type StampSpec,
} from "@agentic-office/types";
import { AnchorIdSchema, DraftRevSchema, FileIdSchema, opt, PageKeySchema } from "../schemas.ts";
import { RectSchema } from "./model-values.ts";

const index = z.number().int().min(0);
const position = z.number().int().min(1);
export const PageSpanSchema: Schema<PageSpan> = z.strictObject({ first: position, last: position });
export const CharRunSchema: Schema<CharRun> = z.strictObject({
  page: PageKeySchema,
  first: index,
  count: position,
});
export const FillValueSchema: Schema<FillValue> = z.union([
  z.strictObject({ t: z.literal("text"), text: z.string() }),
  z.strictObject({ t: z.literal("check"), on: z.boolean() }),
  z.strictObject({ t: z.literal("choose"), exports: z.array(z.string()) }),
  z.strictObject({ t: z.literal("clear") }),
]);
export const PagePlaceSchema: Schema<PagePlace> = z.union([
  z.strictObject({ before: PageKeySchema }),
  z.strictObject({ after: PageKeySchema }),
  z.literal("start"),
  z.literal("end"),
]);
export const MarkTargetSchema: Schema<MarkTarget> = z.union([
  z.strictObject({ text: z.array(CharRunSchema).min(1), quoted: z.string().min(1) }),
  z.strictObject({ area: z.strictObject({ page: PageKeySchema, rect: RectSchema }) }),
  z.strictObject({ field: AnchorIdSchema }),
  z.strictObject({ note: AnchorIdSchema }),
  z.strictObject({ page: PageKeySchema }),
  z.strictObject({ property: z.string().min(1) }),
  z.strictObject({ attachment: z.string().min(1) }),
]);
const pages = z.array(PageKeySchema).min(1);
const spans = z.union([z.array(PageSpanSchema).min(1), z.literal("all")]);
export const StampAtSchema: Schema<StampAt> = z.enum(STAMP_PLACES);
const StampSpecSchema: Schema<StampSpec> = z.strictObject({
  pages,
  at: StampAtSchema,
  text: z.string().min(1),
  numbered: z.boolean(),
  size: z.number().positive(),
});
const bookmark = z.union([
  z.strictObject({ add: z.string().min(1), page: PageKeySchema }),
  z.strictObject({ rename: AnchorIdSchema, to: z.string().min(1), expect: z.string() }),
  z.strictObject({ remove: AnchorIdSchema, expect: z.string() }),
]);
export const PdfOpSchema: Schema<PdfOp> = z.union([
  z.strictObject({
    op: z.literal("fill"),
    field: AnchorIdSchema,
    value: FillValueSchema,
    expect: z.union([z.string(), z.boolean(), z.null()]),
  }),
  z.strictObject({
    op: z.literal("markup"),
    kind: z.enum(["note", "highlight", "underline", "strikeout"]),
    at: z.array(CharRunSchema).min(1),
    text: z.nullable(z.string()),
  }),
  z.strictObject({
    op: z.literal("reply"),
    to: AnchorIdSchema,
    text: z.string().min(1),
    expect: z.string(),
  }),
  z.strictObject({ op: z.literal("remove_note"), note: AnchorIdSchema, expect: z.string() }),
  z.strictObject({
    op: z.literal("note"),
    on: z.union([
      z.strictObject({ field: AnchorIdSchema }),
      z.strictObject({
        page: PageKeySchema,
        x: z.number(),
        top: z.number(),
        words: z.array(RectSchema),
        quoted: z.string(),
        box: opt(z.number().int().min(0)),
        after: opt(z.boolean()),
        mark: opt(z.enum(["highlight", "underline"])),
      }),
    ]),
    text: z.string().min(1),
    printed: z.boolean(),
    ink: opt(z.enum(NOTE_INKS)),
  }),
  z.strictObject({
    op: z.literal("edit_note"),
    note: AnchorIdSchema,
    text: z.string().min(1),
    expect: z.string(),
    ink: opt(z.enum(NOTE_INKS)),
  }),
  z.strictObject({ op: z.literal("stamp"), stamp: StampSpecSchema }),
  z.strictObject({ op: z.literal("unstamp"), stamp: StampSpecSchema }),
  z.strictObject({
    op: z.literal("answer"),
    page: PageKeySchema,
    place: z.number().int().min(0),
    text: z.nullable(z.string().min(1)),
    was: z.nullable(z.string()),
  }),
  z.strictObject({
    op: z.literal("rotate"),
    pages,
    by: z.union([z.literal(90), z.literal(180), z.literal(270)]),
  }),
  z.strictObject({ op: z.literal("move"), pages, place: PagePlaceSchema }),
  z.strictObject({
    op: z.literal("delete_pages"),
    pages: z.array(z.strictObject({ key: PageKeySchema, expect: z.string() })).min(1),
  }),
  z.strictObject({
    op: z.literal("insert"),
    from: FileIdSchema,
    fromDraft: DraftRevSchema,
    pages: spans,
    place: PagePlaceSchema,
    prefix: z.nullable(z.string().min(1)),
  }),
  z.strictObject({ op: z.literal("bookmark"), change: bookmark }),
  z.strictObject({
    op: z.literal("mark"),
    target: MarkTargetSchema,
    reason: z.nullable(z.string()),
  }),
  z.strictObject({ op: z.literal("withdraw_mark"), mark: AnchorIdSchema }),
  z.strictObject({ op: z.literal("fix_text"), at: CharRunSchema, to: z.string() }),
]);
