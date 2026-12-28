// The deck's refusal reasons, which join RefusalReason in refusal.ts. Each carries what the model needs to act
// without another read where that is possible; an option the person must choose is a whole call.
import { z } from "zod";
import {
  CorrectedCallSchema,
  ToolNameSchema,
  type CorrectedCall,
  type Schema,
  type ToolName,
} from "@agentic-office/tools";
import type { AnchorId, ClassId, DeckNodeKind, ThemeSlot } from "@agentic-office/types";
import {
  AnchorCandidateSchema,
  CapabilitySchema,
  type AnchorCandidate,
  type Capability,
} from "../refusal-fields.ts";
import { AnchorIdSchema, DeckNodeKindSchema, opt } from "../schemas.ts";
import { FontShownSchema, type FontShown } from "./fit.ts";
import {
  ClassIdSchema,
  PieceKindSchema,
  PlaceholderNameSchema,
  ThemeSlotSchema,
  type PieceKind,
  type PlaceholderName,
} from "./model-values.ts";

export type DeckRefusal =
  | {
      readonly code: "wrong_unit";
      readonly anchor: AnchorId;
      readonly is: DeckNodeKind | PieceKind;
      readonly wants: string;
      /** The tool that takes this unit; null when the op is right and the unit is not. */
      readonly tool: ToolName | null;
      readonly suggestion: AnchorCandidate | null;
    }
  | {
      readonly code: "read_only_piece";
      readonly anchor: AnchorId;
      readonly why:
        | "chart"
        | "smartart"
        | "media"
        | "ole"
        | "ink"
        | "alternate_content"
        | "master_shape";
      readonly capability: Capability | null;
    }
  | {
      readonly code: "would_depart";
      readonly anchor: AnchorId;
      readonly klass: ClassId;
      readonly prop: string;
      readonly sent: string;
      readonly classValue: string;
      readonly members: number;
      /** The class-wide change, then the same call with departure: true. */
      readonly options: readonly [CorrectedCall, CorrectedCall];
    }
  | {
      readonly code: "off_theme";
      readonly anchor: AnchorId | null;
      readonly what: "color" | "fill";
      readonly sent: string;
      readonly nearest: readonly { readonly slot: ThemeSlot; readonly rgb: string }[];
      readonly options: readonly CorrectedCall[];
    }
  | {
      readonly code: "font_not_in_deck";
      readonly sent: string;
      readonly deckFaces: readonly FontShown[];
      readonly options: readonly CorrectedCall[];
    }
  | {
      readonly code: "class_not_found";
      readonly given: string;
      readonly classes: readonly { readonly id: ClassId; readonly label: string }[];
    }
  | {
      readonly code: "group_shares_box";
      readonly group: AnchorId;
      readonly box: AnchorId;
      readonly others: number;
      readonly options: readonly [CorrectedCall, CorrectedCall];
    }
  | {
      readonly code: "group_member";
      readonly anchor: AnchorId;
      readonly group: AnchorId;
      readonly options: readonly [CorrectedCall, CorrectedCall];
    }
  | {
      readonly code: "outside_group_box";
      readonly anchor: AnchorId;
      readonly group: AnchorId;
      readonly groupBox: string;
      /** How far past which of the group's edges, and where it fits: "0.07 in past its right edge: x 12.06 at most". */
      readonly past?: string;
    }
  | {
      readonly code: "would_leave_slide";
      readonly anchor: AnchorId;
      readonly box: string;
      readonly slide: string;
    }
  | {
      readonly code: "connected_piece";
      readonly anchor: AnchorId;
      readonly connectors: readonly AnchorId[];
    }
  | {
      readonly code: "layout_not_found";
      readonly layout: string;
      readonly candidates: readonly string[];
    }
  | {
      readonly code: "placeholder_not_found";
      readonly layout: string;
      readonly name: string;
      readonly placeholders: readonly string[];
    }
  | {
      readonly code: "placeholder_unmapped";
      readonly anchor: AnchorId;
      readonly layout: string;
      readonly free: readonly string[];
    }
  | {
      readonly code: "empty_placeholder";
      readonly slide: AnchorId;
      readonly placeholder: AnchorId;
      readonly name: PlaceholderName;
    }
  | {
      readonly code: "would_break_links";
      readonly slide: AnchorId;
      readonly links: readonly {
        readonly from: AnchorId;
        readonly slide: number;
        readonly kind: "hyperlink" | "action" | "zoom" | "comment" | "unknown_extension";
      }[];
    }
  | {
      readonly code: "animation_shared";
      readonly anchor: AnchorId;
      readonly targets: readonly AnchorId[];
    }
  | { readonly code: "last_slide"; readonly slide: AnchorId }
  | {
      readonly code: "image_unreadable";
      readonly image: string;
      readonly why: "not_found" | "format" | "too_large" | "svg" | "linked";
      /** Of a file that is not found the nearest names there are; else the session's files. */
      readonly files: readonly string[];
    }
  | { readonly code: "alt_text_needed"; readonly anchor: AnchorId; readonly oldAlt: string }
  | {
      readonly code: "level_out_of_range";
      readonly anchor: AnchorId;
      readonly level: number;
      readonly max: number;
    }
  | {
      readonly code: "chart_not_editable";
      readonly anchor: AnchorId;
      readonly why: ChartKeptWhy;
      readonly detail: string;
    };
/**
 * linked: its points come from a workbook outside the file that PowerPoint reloads; formula: a cell it reads holds a
 * formula; workbook: its own workbook does not open or save; kind: a chart type deck.chart does not change; plots: it
 * combines chart types; layout: its cells are not one block of categories and series; pie: a pie draws one series;
 * names: a table of its workbook would have two heads alike or an empty one; x: the series of a scatter all stand at one
 * line of x values; cells: what a series' values are read from is no line of cells.
 */
export type ChartKeptWhy = "linked" | "formula" | "workbook" | "kind" | "plots" | "layout" | "pie" | "names" | "x" | "cells";
const anchors = z.array(AnchorIdSchema);
const twoCalls = z.tuple([CorrectedCallSchema, CorrectedCallSchema]);
export const DeckRefusalSchema: Schema<DeckRefusal> = z.discriminatedUnion("code", [
  z.strictObject({
    code: z.literal("wrong_unit"),
    anchor: AnchorIdSchema,
    is: z.union([DeckNodeKindSchema, PieceKindSchema]),
    wants: z.string(),
    tool: z.nullable(ToolNameSchema),
    suggestion: z.nullable(AnchorCandidateSchema),
  }),
  z.strictObject({
    code: z.literal("read_only_piece"),
    anchor: AnchorIdSchema,
    why: z.enum(["chart", "smartart", "media", "ole", "ink", "alternate_content", "master_shape"]),
    capability: z.nullable(CapabilitySchema),
  }),
  z.strictObject({
    code: z.literal("would_depart"),
    anchor: AnchorIdSchema,
    klass: ClassIdSchema,
    prop: z.string(),
    sent: z.string(),
    classValue: z.string(),
    members: z.number().int().min(0),
    options: twoCalls,
  }),
  z.strictObject({
    code: z.literal("off_theme"),
    anchor: z.nullable(AnchorIdSchema),
    what: z.enum(["color", "fill"]),
    sent: z.string(),
    nearest: z.array(z.strictObject({ slot: ThemeSlotSchema, rgb: z.string() })),
    options: z.array(CorrectedCallSchema),
  }),
  z.strictObject({
    code: z.literal("font_not_in_deck"),
    sent: z.string(),
    deckFaces: z.array(FontShownSchema),
    options: z.array(CorrectedCallSchema),
  }),
  z.strictObject({
    code: z.literal("class_not_found"),
    given: z.string(),
    classes: z.array(z.strictObject({ id: ClassIdSchema, label: z.string() })),
  }),
  z.strictObject({
    code: z.literal("group_shares_box"),
    group: AnchorIdSchema,
    box: AnchorIdSchema,
    others: z.number().int().min(1),
    options: twoCalls,
  }),
  z.strictObject({
    code: z.literal("group_member"),
    anchor: AnchorIdSchema,
    group: AnchorIdSchema,
    options: twoCalls,
  }),
  z.strictObject({
    code: z.literal("outside_group_box"),
    anchor: AnchorIdSchema,
    group: AnchorIdSchema,
    groupBox: z.string(),
    past: opt(z.string()),
  }),
  z.strictObject({
    code: z.literal("would_leave_slide"),
    anchor: AnchorIdSchema,
    box: z.string(),
    slide: z.string(),
  }),
  z.strictObject({
    code: z.literal("connected_piece"),
    anchor: AnchorIdSchema,
    connectors: anchors,
  }),
  z.strictObject({
    code: z.literal("layout_not_found"),
    layout: z.string(),
    candidates: z.array(z.string()),
  }),
  z.strictObject({
    code: z.literal("placeholder_not_found"),
    layout: z.string(),
    name: z.string(),
    placeholders: z.array(z.string()),
  }),
  z.strictObject({
    code: z.literal("placeholder_unmapped"),
    anchor: AnchorIdSchema,
    layout: z.string(),
    free: z.array(z.string()),
  }),
  z.strictObject({
    code: z.literal("empty_placeholder"),
    slide: AnchorIdSchema,
    placeholder: AnchorIdSchema,
    name: PlaceholderNameSchema,
  }),
  z.strictObject({
    code: z.literal("would_break_links"),
    slide: AnchorIdSchema,
    links: z.array(
      z.strictObject({
        from: AnchorIdSchema,
        slide: z.number().int().min(1),
        kind: z.enum(["hyperlink", "action", "zoom", "comment", "unknown_extension"]),
      }),
    ),
  }),
  z.strictObject({ code: z.literal("animation_shared"), anchor: AnchorIdSchema, targets: anchors }),
  z.strictObject({ code: z.literal("last_slide"), slide: AnchorIdSchema }),
  z.strictObject({
    code: z.literal("image_unreadable"),
    image: z.string(),
    why: z.enum(["not_found", "format", "too_large", "svg", "linked"]),
    files: z.array(z.string()),
  }),
  z.strictObject({
    code: z.literal("alt_text_needed"),
    anchor: AnchorIdSchema,
    oldAlt: z.string(),
  }),
  z.strictObject({
    code: z.literal("level_out_of_range"),
    anchor: AnchorIdSchema,
    level: z.number().int(),
    max: z.number().int().min(1),
  }),
  z.strictObject({
    code: z.literal("chart_not_editable"),
    anchor: AnchorIdSchema,
    why: z.enum(["linked", "formula", "workbook", "kind", "plots", "layout", "pie", "names", "x", "cells"]),
    detail: z.string(),
  }),
]);
