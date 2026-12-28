// The operations' schemas.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import { bookmarkNameSaid } from "./bookmark-name.ts";
import { LANGUAGE_TAG } from "./marks/look.ts";
import type {
  AddBookmark,
  AddComment,
  CallId,
  CellSet,
  DeleteBlocks,
  DocOp,
  DraftRev,
  FillPlace,
  SetField,
  RepeatItem,
  FillSlot,
  FormatRuns,
  InsertBlocks,
  InsertNote,
  LinkTarget,
  MarkSpan,
  NewBlock,
  RowHeight,
  NewLink,
  OpId,
  ReplaceText,
  TypedSpan,
  ReplyComment,
  ResolveComment,
  DeleteComment,
  RewordComment,
  RevertOps,
  ReviewRevisions,
  ReviewSelector,
  RevisionKey,
  SetControl,
  SetCustomXml,
  SetAlt,
  NewCaption,
  NewContents,
  NewPicture,
  SetPicture,
  MakeStyle,
  ChartFigures,
  SetChart,
  SetCheck,
  SetBox,
  SetEquation,
  SetRef,
  SetLink,
  SetList,
  SetProperties,
  ParagraphBorder,
  SetParagraph,
  SetStyle,
  SetTable,
  UpdateToc,
} from "@agentic-office/types";
import { BOOKMARK_NAME, HIGHLIGHTS, LANGUAGE_TAGS } from "@agentic-office/types";
import { RevisionKindSchema, type RevisionKind } from "./revisions.ts";
import { PageLayoutSchema, SetSectionSchema } from "./section-ops.ts";
import {
  AnchorIdSchema,
  CommentKeySchema,
  DraftRevSchema,
  FileIdSchema,
  opt,
  OpIdSchema,
  RevisionKeySchema,
} from "./schemas.ts";
import { TOKEN_SOURCE } from "./marks/tokens.ts";

export * from "./fold-kinds.ts";
export * from "./section-ops.ts";

/** One revision a review decided, as its receipt names it. */
export interface ReviewDecision {
  /** The review_revisions op that made it. */
  readonly op: OpId;
  readonly key: RevisionKey;
  readonly kind: RevisionKind;
  readonly author: string;
  readonly choice: "accept" | "reject";
  /** Revisions that went with it: another author's deletion inside a rejected insertion. */
  readonly with: readonly RevisionKey[];
  /** The words of the cells an accepted cell merge joined, which went into the cell they are joined to. */
  readonly raised?: string;
}
export interface OpBatch {
  /** The draft the model read. */
  readonly base: DraftRev;
  /** 1 to DOC_MAX_OPS. All or none. */
  readonly ops: readonly DocOp[];
  /** One line for the reviewer. Not evidence. */
  readonly note?: string;
}
export interface ProposalEntry {
  readonly op: OpId;
  readonly call: CallId;
  readonly source: DocOp;
  readonly state: "live" | "reverted" | "displaced";
  readonly revisions: readonly RevisionKey[];
  /** What a review_revisions op decided; absent for every other op. */
  readonly decisions?: readonly ReviewDecision[];
}
const SPAN = {
  from: z.number().int().min(0),
  to: z.number().int().min(0),
  marks: z.array(z.enum(["b", "i", "u", "s", "sup", "sub"])),
};
export const MarkSpanSchema: Schema<MarkSpan> = z.strictObject(SPAN);
const TypedSpanSchema: Schema<TypedSpan> = z.strictObject({
  ...SPAN,
  side: opt(z.enum(["before", "after"])),
});
/** A field's, an equation's or a form field's token, as a line types it (NewBlock.fields, ReplaceText.fields). */
const FIELD_TOKEN = z
  .string()
  .regex(new RegExp(`^(?=⟦(?:field|equation|control|check box)(?: [^⟧]|⟧))${TOKEN_SOURCE}$`, "u"));
export const ReplaceTextSchema: Schema<ReplaceText> = z.strictObject({
  op: z.literal("replace_text"),
  anchor: AnchorIdSchema,
  expect: z.string(),
  replace: z.string(),
  marks: opt(z.array(TypedSpanSchema)),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
  fields: opt(z.array(FIELD_TOKEN)),
  words: opt(z.array(z.string().regex(new RegExp(`^${TOKEN_SOURCE}$`, "u")))),
});
export const LinkTargetSchema: Schema<LinkTarget> = z.union([
  z.strictObject({ url: z.string().min(1) }),
  z.strictObject({ bookmark: z.string().min(1) }),
]);
export const NewLinkSchema: Schema<NewLink> = z.strictObject({
  expect: z.string().min(1),
  occurrence: opt(z.number().int().min(1)),
  target: LinkTargetSchema,
});
/** A cell's fill: six hex digits, or "none". */
const FILL = /^(?:[0-9A-Fa-f]{6}|none)$/u;
/** Words' own face (FormatRuns). */
const FACE = {
  color: opt(
    z
      .string()
      .regex(/^(?:[0-9A-Fa-f]{6}|auto)$/u)
      .nullable(),
  ),
  highlight: opt(z.enum(HIGHLIGHTS).nullable()),
  font: opt(z.string().min(1).max(31).nullable()),
  fonts: opt(
    z.strictObject({
      latin: opt(z.string().min(1).max(31).nullable()),
      eastAsia: opt(z.string().min(1).max(31).nullable()),
      complex: opt(z.string().min(1).max(31).nullable()),
    }),
  ),
  size: opt(z.number().min(1).max(1638).nullable()),
  language: opt(z.string().regex(LANGUAGE_TAG).nullable()),
};
/** A table's whole width (SetTable.width). */
const TableWidthSchema = z.union([
  z.strictObject({ points: z.number().positive().max(1584) }),
  z.strictObject({ percent: z.number().positive().max(100) }),
]);
/** A row at most 1584 pt high, Word's tallest (MS-OI29500 2.1.180), and more than 0, which Word requires of exact. */
const RowHeightSchema: Schema<RowHeight> = z.strictObject({
  points: z.number().positive().max(1584),
  rule: z.enum(["exact", "atLeast"]),
});
const NewPictureSchema: Schema<NewPicture> = z.strictObject({
  image: FileIdSchema,
  svg: opt(FileIdSchema),
  alt: z.string(),
  width: opt(z.number().positive().max(1584)),
});
const NewContentsSchema: Schema<NewContents> = z.union([
  z.strictObject({ levels: z.number().int().min(1).max(9) }),
  z.strictObject({ captions: z.string().min(1) }),
]);
/** A caption's label: words with no mark that a field's code reads as its own. */
const NewCaptionSchema: Schema<NewCaption> = z.strictObject({ label: opt(z.string().regex(/^[^"\\⟦⟧\s]+(?: [^"\\⟦⟧\s]+)*$/u)) });
export const NewBlockSchema: Schema<NewBlock> = z.strictObject({
  text: opt(z.string()),
  fields: opt(z.array(FIELD_TOKEN)),
  cells: opt(z.array(z.string())),
  rows: opt(z.array(z.array(z.string()))),
  like: opt(AnchorIdSchema),
  replaces: opt(z.literal(true)),
  links: opt(z.array(NewLinkSchema)),
  marks: opt(z.array(MarkSpanSchema)),
  cellMarks: opt(z.array(z.array(MarkSpanSchema))),
  fills: opt(z.array(z.nullable(z.string().regex(FILL)))),
  cellsLike: opt(z.array(z.nullable(z.union([z.literal("plain"), AnchorIdSchema])))),
  covered: opt(z.array(z.boolean())),
  leaves: opt(z.array(z.boolean())),
  merges: opt(z.array(z.nullable(z.enum(["restart", "continue"])))),
  body: opt(z.literal(true)),
  widths: opt(z.array(z.number().positive())),
  tableStyle: opt(z.string()),
  kept: opt(z.literal(true)),
  withNext: opt(z.literal(true)),
  cellSpaceBefore: opt(z.number().min(0).max(1584)),
  cellSpaceAfter: opt(z.number().min(0).max(1584)),
  layout: opt(z.literal(true)),
  parted: opt(z.literal(true)),
  lined: opt(
    z.strictObject({
      widths: opt(z.array(z.number().positive().max(1584))),
      width: opt(TableWidthSchema),
      face: opt(z.strictObject(FACE)),
      fixed: opt(z.literal(true)),
      lines: opt(z.boolean()),
      gutter: opt(z.number().min(0).max(144)),
      header: opt(z.boolean()),
      words: z.array(z.string()),
      left: opt(z.array(z.string())),
    }),
  ),
  page: opt(PageLayoutSchema),
  heights: opt(z.array(z.nullable(RowHeightSchema))),
  apart: opt(z.enum(["before", "after", "both"])),
  copy: opt(z.literal(true)),
  moved: opt(z.literal(true)),
  section: opt(
    z.strictObject({
      start: z.enum(["nextPage", "continuous", "evenPage", "oddPage"]),
      setup: opt(PageLayoutSchema),
    }),
  ),
  picture: opt(NewPictureSchema),
  contents: opt(NewContentsSchema),
  caption: opt(NewCaptionSchema),
});
export const InsertBlocksSchema: Schema<InsertBlocks> = z.strictObject({
  op: z.literal("insert_blocks"),
  where: z.enum(["before", "after"]),
  anchor: AnchorIdSchema,
  blocks: z.array(NewBlockSchema),
});
export const DeleteBlocksSchema: Schema<DeleteBlocks> = z.strictObject({
  op: z.literal("delete_blocks"),
  targets: z.array(z.strictObject({ anchor: AnchorIdSchema, expect: z.string() })),
});
export const RevertOpsSchema: Schema<RevertOps> = z.strictObject({
  op: z.literal("revert_ops"),
  ops: z.array(OpIdSchema),
});
export const ReviewSelectorSchema: Schema<ReviewSelector> = z.union([
  z.strictObject({ by: z.literal("keys"), keys: z.array(RevisionKeySchema).min(1) }),
  z.strictObject({ by: z.literal("author"), author: z.string().min(1) }),
  z.strictObject({ by: z.literal("turn"), author: z.string().min(1), date: z.string().min(1) }),
  z.strictObject({ by: z.literal("all") }),
]);
export const ReviewChoiceSchema: Schema<ReviewDecision["choice"]> = z.enum(["accept", "reject"]);
export const ReviewRevisionsSchema: Schema<ReviewRevisions> = z.strictObject({
  op: z.literal("review_revisions"),
  choice: ReviewChoiceSchema,
  select: ReviewSelectorSchema,
});
export const ReviewDecisionSchema: Schema<ReviewDecision> = z.strictObject({
  op: OpIdSchema,
  key: RevisionKeySchema,
  kind: RevisionKindSchema,
  author: z.string(),
  choice: ReviewChoiceSchema,
  with: z.array(RevisionKeySchema),
  raised: opt(z.string()),
});
export const AddCommentSchema: Schema<AddComment> = z.strictObject({
  op: z.literal("add_comment"),
  anchor: AnchorIdSchema,
  expect: z.string(),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
  text: z.string(),
});
export const ReplyCommentSchema: Schema<ReplyComment> = z.strictObject({
  op: z.literal("reply_comment"),
  anchor: AnchorIdSchema,
  comment: z.string(),
  occurrence: opt(z.number().int().min(1)),
  key: opt(CommentKeySchema),
  text: z.string(),
});
export const ResolveCommentSchema: Schema<ResolveComment> = z.strictObject({
  op: z.literal("resolve_comment"),
  anchor: AnchorIdSchema,
  comment: z.string(),
  occurrence: opt(z.number().int().min(1)),
  key: opt(CommentKeySchema),
  reopen: opt(z.literal(true)),
});
export const DeleteCommentSchema: Schema<DeleteComment> = z.strictObject({
  op: z.literal("delete_comment"),
  anchor: AnchorIdSchema,
  comment: z.string(),
  occurrence: opt(z.number().int().min(1)),
  key: opt(CommentKeySchema),
});
export const RewordCommentSchema: Schema<RewordComment> = z.strictObject({
  op: z.literal("reword_comment"),
  anchor: AnchorIdSchema,
  key: CommentKeySchema,
  text: z.string(),
});
const span = {
  anchor: AnchorIdSchema,
  expect: z.string(),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
};
export const FillSlotSchema: Schema<FillSlot> = z.strictObject({
  op: z.literal("fill_slot"),
  by: z.enum(["control", "merge_field"]),
  name: z.string().min(1),
  occurrence: opt(z.number().int().min(1)),
  text: opt(z.string()),
  blocks: opt(z.array(NewBlockSchema)),
});
export const FillPlaceSchema: Schema<FillPlace> = z.strictObject({
  op: z.literal("fill_place"),
  anchor: AnchorIdSchema,
  place: z.number().int().min(1),
  text: z.string(),
});
export const SetFieldSchema: Schema<SetField> = z.strictObject({
  op: z.literal("set_field"),
  anchor: AnchorIdSchema,
  field: z.string(),
  nth: opt(z.number().int().min(1)),
  value: z.union([z.string(), z.boolean()]),
  day: opt(z.string()),
});
export const RepeatItemSchema: Schema<RepeatItem> = z.strictObject({
  op: z.literal("repeat_item"),
  anchor: AnchorIdSchema,
  item: z.string(),
  nth: opt(z.number().int().min(1)),
  as: opt(z.number().int()),
});
export const InsertNoteSchema: Schema<InsertNote> = z.strictObject({
  op: z.literal("insert_note"),
  ...span,
  kind: z.enum(["fn", "en"]),
  blocks: z.array(NewBlockSchema).min(1),
});
export const SetLinkSchema: Schema<SetLink> = z.strictObject({
  op: z.literal("set_link"),
  ...span,
  target: z.union([LinkTargetSchema, z.null()]),
  split: opt(z.literal(true)),
});
export const SetControlSchema: Schema<SetControl> = z.strictObject({
  op: z.literal("set_control"),
  ...span,
  control: z.union([z.strictObject({ tag: z.string().min(1), title: opt(z.string()) }), z.null()]),
});
export const AddBookmarkSchema: Schema<AddBookmark> = z.strictObject({
  op: z.literal("add_bookmark"),
  ...span,
  name: z.string().regex(BOOKMARK_NAME, { error: (i) => bookmarkNameSaid(String(i.input)) }),
});
export const SetCustomXmlSchema: Schema<SetCustomXml> = z.strictObject({
  op: z.literal("set_custom_xml"),
  namespace: z.string().min(1),
  key: z.string().min(1),
  value: z.union([z.string(), z.null()]),
});
export const SetCheckSchema: Schema<SetCheck> = z.strictObject({
  op: z.literal("set_check"),
  anchor: AnchorIdSchema,
  box: z.number().int().min(1),
  checked: z.boolean(),
});
export const SetAltSchema: Schema<SetAlt> = z.strictObject({
  op: z.literal("set_alt"),
  anchor: AnchorIdSchema,
  picture: z.number().int().min(1),
  text: z.string(),
});
export const SetPictureSchema: Schema<SetPicture> = z.strictObject({
  op: z.literal("set_picture"),
  anchor: AnchorIdSchema,
  picture: z.number().int().min(1),
  width: opt(z.number().positive().max(1584)),
  height: opt(z.number().positive().max(1584)),
  image: opt(FileIdSchema),
  svg: opt(FileIdSchema),
});
const POINTS = z.array(z.number().nullable());
const ChartFiguresSchema: Schema<ChartFigures> = z.strictObject({
  name: z.string(),
  values: POINTS,
  x: opt(POINTS),
});
export const SetChartSchema: Schema<SetChart> = z.strictObject({
  op: z.literal("set_chart"),
  anchor: AnchorIdSchema,
  picture: z.number().int().min(1),
  title: opt(z.string().nullable()),
  categories: opt(z.array(z.string())),
  series: opt(z.array(ChartFiguresSchema)),
});
export const SetEquationSchema: Schema<SetEquation> = z.strictObject({
  op: z.literal("set_equation"),
  anchor: AnchorIdSchema,
  equation: z.number().int().min(1),
  text: z.string().min(1),
});
export const SetRefSchema: Schema<SetRef> = z.strictObject({
  op: z.literal("set_ref"),
  anchor: AnchorIdSchema,
  ref: opt(z.number().int().min(1)),
  occurrence: opt(z.number().int().min(1)),
  shown: z.string().min(1),
  was: opt(z.array(AnchorIdSchema)),
  page: opt(z.literal(true)),
  caption: opt(z.strictObject({ nth: z.number().int().min(1), of: z.number().int().min(1) })),
});
export const SetBoxSchema: Schema<SetBox> = z.strictObject({
  op: z.literal("set_box"),
  anchor: AnchorIdSchema,
  words: z
    .array(
      z.strictObject({ paragraph: z.number().int().min(1), was: z.string().min(1), text: z.string() }),
    )
    .min(1),
});
export const SetPropertiesSchema: Schema<SetProperties> = z.strictObject({
  op: z.literal("set_properties"),
  title: opt(z.string()),
  subject: opt(z.string()),
  author: opt(z.string()),
  lastModifiedBy: opt(z.string()),
  manager: opt(z.string()),
  company: opt(z.string()),
  keywords: opt(z.string()),
  description: opt(z.string()),
  category: opt(z.string()),
  language: opt(z.string().regex(LANGUAGE_TAGS)),
  unmark: opt(
    z.array(
      z.strictObject({
        language: z.string().regex(/^[^\s,()"]+$/u),
        from: z.enum(["styles", "runs"]),
      }),
    ),
  ),
  editing: opt(z.enum(["none", "forms", "comments", "trackedChanges", "readOnly"])),
});
export const SetStyleSchema: Schema<SetStyle> = z.strictObject({
  op: z.literal("set_style"),
  anchor: AnchorIdSchema,
  style: z.string().min(1),
  clear: opt(z.boolean()),
});
export const MakeStyleSchema: Schema<MakeStyle> = z.strictObject({
  op: z.literal("make_style"),
  name: z.string().min(1).max(253),
  like: z.string().min(1),
});
export const SetListSchema: Schema<SetList> = z.strictObject({
  op: z.literal("set_list"),
  anchor: AnchorIdSchema,
  like: opt(AnchorIdSchema),
  level: opt(z.number().int().min(0).max(8)),
  remove: opt(z.boolean()),
  keepIndent: opt(z.boolean()),
  kind: opt(z.enum(["bullet", "number"])),
  numbers: opt(z.string().min(2).max(9)),
  outline: opt(z.array(z.string().min(1).max(40)).min(1).max(9)),
  form: opt(z.string().min(1).max(40)),
  fresh: opt(z.boolean()),
});
export const ScriptSchema: Schema<NonNullable<FormatRuns["script"]>> = z.enum([
  "superscript",
  "subscript",
  "baseline",
]);
export const FormatRunsSchema: Schema<FormatRuns> = z.strictObject({
  op: z.literal("format_runs"),
  anchor: AnchorIdSchema,
  expect: opt(z.string()),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  underline: opt(z.boolean()),
  strike: opt(z.boolean()),
  script: opt(ScriptSchema),
  characterStyle: opt(z.string().min(1).nullable()),
  link: opt(z.boolean()),
  clear: opt(z.boolean()),
  ...FACE,
  mark: opt(z.boolean()),
});
/** A paragraph border's kinds. */
export const ParagraphBorderSchema: Schema<ParagraphBorder> = z.enum([
  "box",
  "top",
  "bottom",
  "left",
  "none",
]);
/** One to three language tags as Word writes them in w:lang, comma-separated: a style's own (set_paragraph). */
const WRITTEN_TAG = LANGUAGE_TAG.source.replace(/^\^|\$$/gu, "");
const WRITTEN_TAGS = new RegExp(`^${WRITTEN_TAG}(?:, ?${WRITTEN_TAG}){0,2}$`, "u");
/** A colour as six hex digits, as Word writes one. */
export const HexColorSchema: Schema<string> = z.string().regex(/^[0-9A-Fa-f]{6}$/u);
/** A fill: six hex digits, or "none". */
export const ShadeSchema: Schema<string> = z.string().regex(/^(?:[0-9A-Fa-f]{6}|none)$/u);
export const SetParagraphSchema: Schema<SetParagraph> = z.strictObject({
  op: z.literal("set_paragraph"),
  anchor: AnchorIdSchema,
  spaceBefore: opt(z.number().min(0).max(1584).nullable()),
  spaceAfter: opt(z.number().min(0).max(1584).nullable()),
  // Word's least and most of a multiple of lines: 0.7 pt and 1584 pt of a 12 pt line.
  lineSpacing: opt(z.number().min(0.06).max(132).nullable()),
  keepWithNext: opt(z.boolean().nullable()),
  keepLines: opt(z.boolean().nullable()),
  align: opt(z.enum(["left", "center", "right", "justify"]).nullable()),
  pageBreakBefore: opt(z.boolean().nullable()),
  toStyle: opt(z.boolean()),
  ofStyle: opt(z.string().min(1)),
  font: opt(z.string().min(1).max(64)),
  fonts: opt(
    z.strictObject({
      latin: opt(z.string().min(1).max(64)),
      eastAsia: opt(z.string().min(1).max(64)),
      complex: opt(z.string().min(1).max(64)),
    }),
  ),
  size: opt(z.number().min(1).max(1638)),
  color: opt(z.string().regex(/^(?:[0-9A-Fa-f]{6}|auto)$/u)),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  language: opt(z.string().regex(WRITTEN_TAGS).nullable()),
  border: opt(z.nullable(ParagraphBorderSchema)),
  borderColor: opt(HexColorSchema),
  shade: opt(z.nullable(ShadeSchema)),
  indent: opt(
    z
      .strictObject({
        left: opt(z.number().min(-1584).max(1584)),
        right: opt(z.number().min(-1584).max(1584)),
        first: opt(z.number().min(-1584).max(1584)),
      })
      .nullable(),
  ),
  tabs: opt(
    z
      .array(
        z.strictObject({
          pos: z.number().min(-1584).max(1584),
          align: opt(z.enum(["center", "right", "decimal", "bar"])),
          leader: opt(z.enum(["dot", "hyphen", "underscore", "heavy", "middleDot"])),
        }),
      )
      .max(64)
      .nullable(),
  ),
  // Read back from the journal; no tool's input schema takes it.
  rule: opt(z.literal(true)),
});
export const CellSetSchema: Schema<CellSet> = z.strictObject({
  anchor: AnchorIdSchema,
  fill: opt(z.string().regex(FILL)),
  merge: opt(z.enum(["restart", "continue", "none"])),
  span: opt(z.number().int().min(1).max(63)),
  then: opt(
    z.array(
      z.strictObject({
        text: z.string(),
        marks: opt(z.array(MarkSpanSchema)),
        fill: opt(z.string().regex(FILL)),
      }),
    ),
  ),
});
export const SetTableSchema: Schema<SetTable> = z.strictObject({
  op: z.literal("set_table"),
  anchor: AnchorIdSchema,
  tableStyle: opt(z.string().min(1)),
  borders: opt(z.enum(["none", "light", "single", "style"])),
  breakAcrossPages: opt(z.boolean()),
  widths: opt(z.array(z.number().positive().max(1584).nullable()).min(1).max(63)),
  headerRow: opt(z.boolean()),
  width: opt(z.nullable(TableWidthSchema)),
  fixedColumns: opt(z.boolean()),
  gutter: opt(z.nullable(z.number().min(0).max(144))),
  cells: opt(z.array(CellSetSchema).min(1)),
  rowHeight: opt(z.nullable(RowHeightSchema)),
});
export const UpdateTocSchema: Schema<UpdateToc> = z.strictObject({
  op: z.literal("update_toc"),
  pages: opt(z.array(z.strictObject({ anchor: AnchorIdSchema, page: z.number().int().min(1) }))),
  numbers: opt(z.array(z.strictObject({ anchor: AnchorIdSchema, held: opt(z.number().int().min(0)), number: z.string() }))),
  held: opt(
    z.array(
      z.strictObject({
        instr: z.string(),
        takes: z.array(
          z.strictObject({
            kind: z.string(),
            level: z.number().int(),
            numbers: z.enum(["whole", "bare", "none"]),
          }),
        ),
        keeps: z.array(z.strictObject({ text: z.string(), level: z.number().int() })),
        leaves: z.array(z.string()),
        pages: z.array(z.strictObject({ text: z.string(), page: z.string() })),
        starts: opt(
          z.array(z.strictObject({ level: z.number().int(), of: z.string(), as: z.string() })),
        ),
        off: z.nullable(z.string()),
      }),
    ),
  ),
});
export const DocOpSchema: Schema<DocOp> = z.union([
  ReplaceTextSchema,
  InsertBlocksSchema,
  DeleteBlocksSchema,
  RevertOpsSchema,
  ReviewRevisionsSchema,
  AddCommentSchema,
  ReplyCommentSchema,
  ResolveCommentSchema,
  DeleteCommentSchema,
  RewordCommentSchema,
  SetStyleSchema,
  MakeStyleSchema,
  SetListSchema,
  FormatRunsSchema,
  SetParagraphSchema,
  SetTableSchema,
  FillSlotSchema,
  FillPlaceSchema,
  SetFieldSchema,
  RepeatItemSchema,
  InsertNoteSchema,
  SetLinkSchema,
  SetControlSchema,
  AddBookmarkSchema,
  SetCustomXmlSchema,
  SetCheckSchema,
  SetAltSchema,
  SetPictureSchema,
  SetChartSchema,
  SetEquationSchema,
  SetRefSchema,
  SetBoxSchema,
  SetPropertiesSchema,
  SetSectionSchema,
  UpdateTocSchema,
]);
export const DOC_OP_KINDS: readonly [DocOp["op"], ...DocOp["op"][]] = [
  "replace_text",
  "insert_blocks",
  "delete_blocks",
  "revert_ops",
  "review_revisions",
  "add_comment",
  "reply_comment",
  "resolve_comment",
  "delete_comment",
  "reword_comment",
  "set_style",
  "make_style",
  "set_list",
  "format_runs",
  "set_paragraph",
  "set_table",
  "fill_slot",
  "fill_place",
  "set_field",
  "repeat_item",
  "insert_note",
  "set_link",
  "set_control",
  "add_bookmark",
  "set_custom_xml",
  "set_check",
  "set_alt",
  "set_picture",
  "set_chart",
  "set_equation",
  "set_ref",
  "set_box",
  "set_properties",
  "set_section",
  "update_toc",
];
/**
 * The most operations one batch holds. A save cuts what the folder asks into as many batches as it needs, and reads the
 * document again after each, so a long table's look goes in few.
 */
export const DOC_MAX_OPS = 2000;
export const OpBatchSchema: Schema<OpBatch> = z.strictObject({
  base: DraftRevSchema,
  ops: z.array(DocOpSchema).min(1).max(DOC_MAX_OPS),
  note: opt(z.string()),
});
export const ProposalEntrySchema: Schema<ProposalEntry> = z.strictObject({
  op: OpIdSchema,
  call: CallIdSchema,
  source: DocOpSchema,
  state: z.enum(["live", "reverted", "displaced"]),
  revisions: z.array(RevisionKeySchema),
  decisions: opt(z.array(ReviewDecisionSchema)),
});
