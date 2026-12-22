// Schemas for the document ids and the anchor map. @agentic-office/types holds the types and no zod.
import { z } from "zod";
import { brandedInt, brandedString, type Schema } from "@agentic-office/tools";
import type {
  AnchorEntry,
  AnchorFate,
  AnchorId,
  AnchorMap,
  AnyAnchorEntry,
  AnyTarget,
  BlockKind,
  DeckAnchorEntry,
  DeckNodeKind,
  ChangeMode,
  ObjRef,
  PageKey,
  PdfAnchorEntry,
  CommentKey,
  ContentHash,
  DraftRev,
  FileId,
  IdempotencyKey,
  OpId,
  PartName,
  ProposalId,
  RetiredAnchor,
  RevisionKey,
  SheetTarget,
  SlideKey,
  StoryScope,
  TurnStamp,
  VersionId,
} from "@agentic-office/types";

/** An exactly optional field: absent, never `undefined` (exactOptionalPropertyTypes). */
export function opt<T>(schema: Schema<T>): z.ZodExactOptional<Schema<T>> {
  return z.exactOptional(schema);
}

/** What a new deck paragraph has for its bullet: "•", "none", or its list's first number ("1.", "1)", "a.", "a)"). */
export const NewBulletSchema: Schema<string> = z.string().regex(/^(?:none|•|(?:[1-9]\d{0,2}|[a-z])[.)])$/u);

// The shape only. The check character is checked where a model's text becomes an anchor, so a typo gets its own refusal.
export const AnchorIdSchema: Schema<AnchorId> = brandedString<AnchorId>(/^[0-9a-hjkmnp-tv-z]{6}$/);
/** A workbook result names its cells, lines and sheets as a claim names them, so no shape is held but text. */
export const SheetTargetSchema: Schema<SheetTarget> = brandedString<SheetTarget>(/\S/u);
/** Any format's target where a result names one: the formats' members in one union, as AnchorMapSchema's entries. */
export const AnyTargetSchema: Schema<AnyTarget> = z.union([AnchorIdSchema, SheetTargetSchema]);
export const DraftRevSchema: Schema<DraftRev> = brandedInt<DraftRev>(0);
export const OpIdSchema: Schema<OpId> = brandedInt<OpId>(1);
export const RevisionKeySchema: Schema<RevisionKey> = brandedString<RevisionKey>(/^rev:-?\d+$/);
export const CommentKeySchema: Schema<CommentKey> = brandedString<CommentKey>(/^cmt:-?\d+$/);
export const ProposalIdSchema: Schema<ProposalId> = brandedString<ProposalId>();
export const IdempotencyKeySchema: Schema<IdempotencyKey> =
  brandedString<IdempotencyKey>(/^[0-9a-f]{64}$/);
export const PartNameSchema: Schema<PartName> = brandedString<PartName>(/^\//);
export const FileIdSchema: Schema<FileId> = brandedString<FileId>();
export const VersionIdSchema: Schema<VersionId> = brandedString<VersionId>();
export const ContentHashSchema: Schema<ContentHash> = brandedString<ContentHash>(/^[0-9a-f]{64}$/);

export const ChangeModeSchema: Schema<ChangeMode> = z.enum(["tracked", "direct"]);
export const StoryScopeSchema: Schema<StoryScope> = z.union([
  z.literal("body"),
  z.templateLiteral(["hdr", z.number().int()]),
  z.templateLiteral(["ftr", z.number().int()]),
  z.literal("fn"),
  z.literal("en"),
  z.literal("cmt"),
]);
export const TurnStampSchema: Schema<TurnStamp> = z.strictObject({
  author: z.string(),
  date: z.string(),
});

export const BlockKindSchema: Schema<BlockKind> = z.enum([
  "heading",
  "paragraph",
  "list_item",
  "table",
  "row",
  "cell",
  "opaque",
  "section_mark",
]);
export const AnchorEntrySchema: Schema<AnchorEntry> = z.strictObject({
  format: opt(z.literal("docx")),
  anchor: AnchorIdSchema,
  scope: StoryScopeSchema,
  path: z.array(z.number().int().min(0)),
  kind: BlockKindSchema,
  name: opt(z.string()),
});
/** <p:sldId id>: 256 to 2^31 - 1 as PowerPoint writes it; a script may have written a lower one, which is read as it is. */
export const SlideKeySchema: Schema<SlideKey> = brandedInt<SlideKey>(0);
export const DeckNodeKindSchema: Schema<DeckNodeKind> = z.enum([
  "slide",
  "piece",
  "member",
  "bullet_group",
  "paragraph",
  "cell",
  "notes",
]);
export const DeckAnchorEntrySchema: Schema<DeckAnchorEntry> = z.strictObject({
  format: z.literal("pptx"),
  anchor: AnchorIdSchema,
  kind: DeckNodeKindSchema,
  slide: SlideKeySchema,
  path: z.array(z.number().int().min(-1)),
  name: opt(z.string()),
});
/** "o12" for a page of the version the session opened, "n3" for one a turn inserted. */
export const PageKeySchema: Schema<PageKey> = brandedString<PageKey>(/^[on]\d+$/);
/** "12 0": an object's number and generation. */
export const ObjRefSchema: Schema<ObjRef> = brandedString<ObjRef>(/^\d+ \d+$/);
export const PdfAnchorEntrySchema: Schema<PdfAnchorEntry> = z.strictObject({
  format: z.literal("pdf"),
  anchor: AnchorIdSchema,
  kind: z.enum(["field", "block", "note", "bookmark", "mark", "box", "place", "page"]),
  page: z.nullable(PageKeySchema),
  ref: z.nullable(ObjRefSchema),
  nm: z.nullable(z.string()),
  block: z.nullable(z.number().int().min(0)),
  name: opt(z.string()),
});
export const RetiredAnchorSchema: Schema<RetiredAnchor> = z.strictObject({
  anchor: AnchorIdSchema,
  byOp: z.nullable(OpIdSchema),
  inDraft: DraftRevSchema,
});
/** A stored map of any format. */
export const AnchorMapSchema: Schema<AnchorMap<AnyAnchorEntry>> = z.strictObject({
  entries: z.array(z.union([AnchorEntrySchema, DeckAnchorEntrySchema, PdfAnchorEntrySchema])),
  retired: z.array(RetiredAnchorSchema),
});
export const AnchorFateSchema: Schema<AnchorFate> = z.discriminatedUnion("fate", [
  z.strictObject({ fate: z.literal("live") }),
  z.strictObject({ fate: z.literal("deleted"), byOp: OpIdSchema, inDraft: DraftRevSchema }),
  z.strictObject({ fate: z.literal("never_issued"), nearest: z.array(AnchorIdSchema) }),
  z.strictObject({ fate: z.literal("other_document"), doc: z.string() }),
  z.strictObject({ fate: z.literal("outside_version"), inDraft: DraftRevSchema }),
  z.strictObject({ fate: z.literal("lost_in_outside_save"), inDraft: DraftRevSchema }),
]);
