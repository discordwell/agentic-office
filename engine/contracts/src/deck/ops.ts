// A deck batch and the schemas of DeckOp, whose types are in @agentic-office/types (types/src/deck.ts). One
// call is one batch, applied all or none, in fixed phases.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import {
  BOX_FRAMES,
  DECK_NUMBERS,
  type CallId,
  type DeckOp,
  type DraftRev,
  type IdempotencyKey,
  type NewParagraph,
  type OpId,
  type ProposalId,
} from "@agentic-office/types";
import { keyOfNormalized } from "../idempotency.ts";
import { ScriptSchema } from "../ops.ts";
import { AnchorIdSchema, DraftRevSchema, FileIdSchema, NewBulletSchema, opt, OpIdSchema } from "../schemas.ts";
import { rowSchema } from "../tools/deck-row-inputs.ts";
import { CONNECT_SIDES } from "../tools/deck-shape-inputs.ts";
import { AddChartSchema, chartFill, ChartDataSchema, ChartLookSchema } from "./chart-ops.ts";
import { ShapesOpSchema } from "./compose-ops.ts";
import { DeckLookSchema } from "./file-props.ts";
import { AddMasterPictureSchema, EditMasterPieceSchema, SetDrawnPictureSchema, SetDrawnWordsSchema } from "./master-ops.ts";
import { ClassIdSchema, EmuSchema, ImageCropSchema } from "./model-values.ts";

/** ThemeSlot's twelve, as a record's keys. */
const THEME_SLOTS = [
  "dk1",
  "dk2",
  "lt1",
  "lt2",
  "hlink",
  "folHlink",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
] as const;

/** 1 to 400 ops. All or none. Every anchor and expect names draft `base`. */
export interface DeckBatch {
  readonly base: DraftRev;
  readonly ops: readonly DeckOp[];
  readonly note?: string;
}
/** A deck op as the proposal records it, with the base it was read at, so replay and doc.revert apply it again. */
export interface DeckSource {
  readonly deck: DeckOp;
  readonly base: DraftRev;
}
export interface DeckProposalEntry {
  readonly op: OpId;
  readonly call: CallId;
  readonly source: DeckSource;
  readonly state: "live" | "reverted" | "displaced";
}

/** A deck call holds up to 400 ops: a deck-wide rename is often more than 100 edits. */
const MAX_OPS = 400;

/** Keys sorted and absent optionals left out, so two spellings of one operation hash alike. */
function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (typeof value !== "object" || value === null) return value;
  return Object.fromEntries(
    Object.entries(value)
      .filter(([, v]) => v !== undefined)
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([k, v]) => [k, canonical(v)]),
  );
}

/** As for Word: over the normalized operations; base and note left out. */
export function deriveDeckIdempotencyKey(proposal: ProposalId, batch: DeckBatch): IdempotencyKey {
  return keyOfNormalized(proposal, batch.ops.map(canonical));
}

const level = z.number().int().min(1).max(9);
const target = z.strictObject({ anchor: AnchorIdSchema, expect: z.string() });
const targets = z.array(target).min(1);
const upTo = opt(z.union([z.literal("in proportion"), z.number()]));
const color = z.string().min(1);
const NewParagraphSchema: Schema<NewParagraph> = z.strictObject({
  text: z.string(),
  level: opt(level),
  like: opt(AnchorIdSchema),
  bullet: opt(NewBulletSchema),
  keep: opt(z.number().int().min(1)),
});
const swap = z.strictObject({ expect: z.string(), to: z.string() });
const face = opt(z.nullable(z.string().min(1)));
const lookProps = z.strictObject({
  font: opt(z.string().min(1)),
  fonts: opt(z.strictObject({ latin: face, eastAsia: face, complex: face })),
  sizePt: opt(z.number().positive()),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  underline: opt(z.boolean()),
  color: opt(color),
  fill: opt(z.nullable(color)),
  outline: opt(z.nullable(z.strictObject({ pt: z.number().positive(), color }))),
  anchored: opt(z.enum(["top", "middle", "bottom"])),
  align: opt(z.nullable(z.enum(["left", "center", "right", "justify"]))),
  lineSpacing: opt(z.nullable(z.number().positive())),
  spaceBefore: opt(z.nullable(z.number().min(0))),
  spaceAfter: opt(z.nullable(z.number().min(0))),
  bullet: opt(z.string()),
});
const slideAfter = z.union([AnchorIdSchema, z.literal("start")]);

const TextOpSchemas = [
  z.strictObject({
    op: z.literal("replace_words"),
    anchor: z.nullable(AnchorIdSchema),
    slide: opt(z.number().int().min(1)),
    expect: z.string(),
    replace: z.string(),
    occurrence: opt(z.number().int().min(1)),
    exact: opt(z.boolean()),
    place: opt(z.string()),
  }),
  z.strictObject({
    op: z.literal("insert_paragraphs"),
    anchor: AnchorIdSchema,
    where: z.enum(["before", "after", "start", "end", "all"]),
    paragraphs: z.array(NewParagraphSchema).min(1),
    box: opt(
      z.strictObject({
        x: EmuSchema,
        y: EmuSchema,
        w: z.nullable(EmuSchema),
        h: z.nullable(EmuSchema),
        like: z.nullable(AnchorIdSchema),
        wordsPt: z.nullable(z.number().positive()),
        framed: opt(z.enum(BOX_FRAMES)),
        beside: opt(z.boolean()),
      }),
    ),
  }),
  z.strictObject({
    op: z.literal("delete_units"),
    targets: z
      .array(z.strictObject({ anchor: AnchorIdSchema, expect: z.string(), alone: opt(z.boolean()) }))
      .min(1),
  }),
  z.strictObject({
    op: z.literal("deck_format_runs"),
    anchor: AnchorIdSchema,
    expect: opt(z.string()),
    occurrence: opt(z.number().int().min(1)),
    exact: opt(z.boolean()),
    bold: opt(z.boolean()),
    italic: opt(z.boolean()),
    underline: opt(z.boolean()),
    strike: opt(z.boolean()),
    script: opt(ScriptSchema),
    color: opt(color),
    departure: z.boolean(),
  }),
  z.strictObject({
    op: z.literal("set_level"),
    items: z
      .array(
        z.strictObject({
          anchor: AnchorIdSchema,
          expect: z.string(),
          level: z.number().int(),
          alone: z.boolean(),
        }),
      )
      .min(1),
  }),
  z.strictObject({
    op: z.literal("move_bullets"),
    items: targets,
    alone: opt(z.boolean()),
    where: z.enum(["before", "after", "into"]),
    to: AnchorIdSchema,
  }),
] as const;
const NewTableFields = {
  rows: z.array(z.array(z.string()).min(1)).min(1),
  header: z.boolean(),
  widths: z.nullable(z.array(EmuSchema).min(1)),
  sizePt: z.nullable(z.number().positive()),
  alt: z.nullable(z.string()),
};
/** What every edit_table op names: a table or a cell of it, and its text. */
const EditTable = { op: z.literal("edit_table"), anchor: AnchorIdSchema, expect: z.string() };
const TableOpSchemas = [
  z.strictObject({
    op: z.literal("add_table"),
    anchor: AnchorIdSchema,
    box: z.nullable(z.strictObject({ x: EmuSchema, y: EmuSchema, w: EmuSchema, h: EmuSchema })),
    ...NewTableFields,
  }),
  z.strictObject({
    ...EditTable,
    edit: z.enum(["add_row", "add_column"]),
    where: z.enum(["before", "after"]),
    cells: z.array(z.string()).min(1),
    like: opt(z.array(z.nullable(AnchorIdSchema))),
    colorsLike: opt(z.array(z.nullable(AnchorIdSchema))),
    fills: opt(z.array(z.nullable(z.string()))),
    colors: opt(z.array(z.nullable(z.string()))),
  }),
  z.strictObject({ ...EditTable, edit: z.literal("color_cell"), like: z.nullable(AnchorIdSchema) }),
  z.strictObject({
    ...EditTable,
    edit: z.enum(["delete_row", "delete_column"]),
  }),
  z.strictObject({
    ...EditTable,
    edit: z.literal("move_row"),
    where: z.enum(["before", "after"]),
    to: AnchorIdSchema,
  }),
  z.strictObject({
    ...EditTable,
    edit: z.literal("size_columns"),
    width: z.nullable(z.union([EmuSchema, z.literal("content")])),
    widths: z.nullable(z.array(EmuSchema).min(1)),
  }),
  z.strictObject({ ...EditTable, edit: z.literal("size_rows"), height: EmuSchema }),
  z.strictObject({ ...EditTable, edit: z.literal("size_text"), sizePt: z.number().positive(), upTo }),
  z.strictObject({
    ...EditTable,
    edit: z.literal("rule_cells"),
    lines: z.nullable(
      z.union([z.literal("none"), z.strictObject({ pt: z.number().positive(), color, between: z.boolean() })]),
    ),
  }),
  z.strictObject({ ...EditTable, edit: z.literal("mark_header"), header: z.boolean() }),
] as const;
const BoxShape = z.strictObject({ x: EmuSchema, y: EmuSchema, w: EmuSchema, h: EmuSchema });
const PictureAddSchema = z.strictObject({
  op: z.literal("add_picture"),
  anchor: AnchorIdSchema,
  image: FileIdSchema,
  name: opt(z.string().min(1)),
  alt: z.string().min(1),
  box: z.nullable(BoxShape),
  crop: opt(z.union([z.literal("fill"), ImageCropSchema])),
  into: opt(z.string().min(1)),
});
const DrawingAddSchema = z.strictObject({
  op: z.literal("add_drawing"),
  anchor: AnchorIdSchema,
  svg: z.string().min(1),
  alt: z.string(),
  name: z.nullable(z.string()),
  area: z.nullable(BoxShape),
});
const connectEnd = z.nullable(
  z.strictObject({ anchor: AnchorIdSchema, side: z.nullable(z.enum(CONNECT_SIDES)) }),
);
const point = z.strictObject({ x: EmuSchema, y: EmuSchema });
const ConnectOpSchema = z.strictObject({
  op: z.literal("connect"),
  slide: AnchorIdSchema,
  connector: z.nullable(z.strictObject({ anchor: AnchorIdSchema, expect: z.string() })),
  from: connectEnd,
  to: connectEnd,
  points: opt(z.strictObject({ from: point, to: point })),
  run: z.nullable(z.enum(["straight", "elbow", "curved"])),
  heads: z.nullable(z.strictObject({ from: z.boolean(), to: z.boolean() })),
  color: z.nullable(z.string()),
  widthPt: z.nullable(z.number().positive()),
  dash: z.nullable(z.enum(["solid", "dash", "dot"])),
  text: z.nullable(z.string()),
});
const LookOpSchemas = [
  ConnectOpSchema,
  z.strictObject({
    op: z.literal("place"),
    targets,
    member: z.boolean(),
    move: opt(
      z.union([
        z.strictObject({ dx: EmuSchema, dy: EmuSchema }),
        z.strictObject({ x: z.nullable(EmuSchema), y: z.nullable(EmuSchema) }),
      ]),
    ),
    size: opt(
      z.strictObject({
        w: z.nullable(EmuSchema),
        h: z.nullable(EmuSchema),
        keepAspect: z.boolean(),
      }),
    ),
    align: opt(
      z.strictObject({
        edge: z.enum(["left", "center", "right", "top", "middle", "bottom"]),
        to: z.enum(["selection", "slide"]),
      }),
    ),
    distribute: opt(z.enum(["horizontal", "vertical"])),
    order: opt(z.enum(["front", "back", "forward", "backward", "listed"])),
    row: opt(
      rowSchema(AnchorIdSchema, z.array(z.union([z.string(), z.array(z.string()).min(1)])).min(1)),
    ),
    copy: opt(
      z.strictObject({
        x: EmuSchema,
        y: EmuSchema,
        w: EmuSchema,
        h: EmuSchema,
        text: z.nullable(z.union([z.string(), z.array(z.string()).min(1)])),
        over: opt(AnchorIdSchema),
        grow: opt(z.boolean()),
        on: opt(AnchorIdSchema),
        preset: opt(z.string()),
      }),
    ),
  }),
  z.strictObject({
    op: z.literal("replace_picture"),
    targets: z
      .array(
        z.strictObject({
          anchor: AnchorIdSchema,
          expect: z.string(),
          image: z.nullable(FileIdSchema),
          from: opt(AnchorIdSchema),
          name: opt(z.string().min(1)),
          fit: z.enum(["fill", "fit"]),
          alt: z.string(),
          altTitle: opt(z.string()),
          link: opt(z.string()),
          aspect: opt(z.enum(["fit", "fill"])),
          crop: opt(ImageCropSchema),
        }),
      )
      .min(1),
  }),
  z.strictObject({
    op: z.literal("set_look"),
    set: lookProps,
    departure: z.boolean(),
    fontAsked: z.boolean(),
    asSaid: z.boolean(),
    upTo,
    targets: z.array(z.union([z.strictObject({ class: ClassIdSchema }), target])).min(1),
  }),
  z.strictObject({
    op: z.literal("match"),
    scope: z.union([z.array(AnchorIdSchema).min(1), z.literal("deck")]),
  }),
  z.strictObject({
    op: z.literal("set_theme"),
    colors: z.partialRecord(z.enum(THEME_SLOTS), swap),
    fonts: z.strictObject({ heading: opt(swap), body: opt(swap) }),
    fontAsked: z.boolean(),
    master: opt(z.string()),
  }),
  z.strictObject({
    op: z.literal("set_file"),
    title: opt(z.string()),
    author: opt(z.string()),
    language: opt(z.string()),
    allWords: opt(z.boolean()),
    size: opt(z.strictObject({ cx: z.number().int(), cy: z.number().int() })),
    look: opt(DeckLookSchema),
  }),
] as const;
const SlideOpSchemas = [
  z.strictObject({
    op: z.literal("set_footers"),
    footer: opt(z.string().min(1)),
    numbers: opt(z.enum(DECK_NUMBERS)),
    master: opt(z.string()),
  }),
  z.strictObject({
    op: z.literal("add_slide"),
    layout: z.string(),
    after: slideAfter,
    master: opt(z.string()),
    fill: z.record(
      z.string(),
      z.union([
        z.string(),
        z.array(z.union([z.string(), NewParagraphSchema])),
        z.strictObject({ table: z.strictObject(NewTableFields) }),
        chartFill,
      ]),
    ),
    notes: z.nullable(z.string()),
    section: opt(z.string()),
    leave: opt(z.array(z.string())),
  }),
  z.strictObject({
    op: z.literal("duplicate_slide"),
    slide: AnchorIdSchema,
    expect: z.string(),
    after: z.nullable(slideAfter),
    replace: z.array(z.strictObject({ expect: z.string().min(1), replace: z.string() })),
  }),
  z.strictObject({
    op: z.literal("move_slide"),
    slide: AnchorIdSchema,
    expect: z.string(),
    after: slideAfter,
    section: opt(z.string()),
  }),
  z.strictObject({
    op: z.literal("delete_slide"),
    slide: AnchorIdSchema,
    expect: z.string(),
    links: z.enum(["refuse", "remove"]),
  }),
  z.strictObject({
    op: z.enum(["hide_slide", "unhide_slide"]),
    slide: AnchorIdSchema,
    expect: z.string(),
  }),
  z.strictObject({
    op: z.literal("set_background"),
    slide: AnchorIdSchema,
    expect: z.string(),
    ground: z.nullable(
      z.union([
        z.strictObject({ color: z.string() }),
        z.strictObject({ image: FileIdSchema }),
        z.strictObject({ media: z.string() }),
      ]),
    ),
  }),
  z.strictObject({
    op: z.literal("section_start"),
    name: z.string().min(1),
    slide: AnchorIdSchema,
    expect: z.string(),
  }),
  z.strictObject({ op: z.literal("section_rename"), name: z.string(), to: z.string().min(1) }),
  z.strictObject({ op: z.literal("section_delete"), name: z.string() }),
  z.strictObject({
    op: z.literal("apply_layout"),
    slide: AnchorIdSchema,
    expect: z.string(),
    layout: z.string(),
    put: z.record(z.string(), z.string()),
  }),
  z.strictObject({
    op: z.literal("add_placeholder"),
    slide: AnchorIdSchema,
    expect: z.string(),
    name: z.string().min(1),
    paragraphs: z.array(NewParagraphSchema),
    before: opt(AnchorIdSchema),
    replaces: opt(AnchorIdSchema),
  }),
] as const;
export const DeckOpSchema: Schema<DeckOp> = z.union([
  ...TextOpSchemas,
  ...TableOpSchemas,
  ShapesOpSchema,
  PictureAddSchema,
  DrawingAddSchema,
  ...LookOpSchemas,
  ChartDataSchema,
  AddChartSchema,
  ChartLookSchema,
  AddMasterPictureSchema,
  EditMasterPieceSchema,
  SetDrawnPictureSchema,
  SetDrawnWordsSchema,
  ...SlideOpSchemas,
]);
export const DeckBatchSchema: Schema<DeckBatch> = z.strictObject({
  base: DraftRevSchema,
  ops: z.array(DeckOpSchema).min(1).max(MAX_OPS),
  note: opt(z.string()),
});
export const DeckSourceSchema: Schema<DeckSource> = z.strictObject({
  deck: DeckOpSchema,
  base: DraftRevSchema,
});
export const DeckProposalEntrySchema: Schema<DeckProposalEntry> = z.strictObject({
  op: OpIdSchema,
  call: CallIdSchema,
  source: DeckSourceSchema,
  state: z.enum(["live", "reverted", "displaced"]),
});
