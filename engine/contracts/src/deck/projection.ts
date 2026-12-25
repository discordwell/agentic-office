// One projection value of a deck, from which P-A and the plain control are rendered, so the tools, the CLI and the
// tests cannot drift apart. @agentic-office/contracts/deck-view renders it.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, Box, ClassId, Emu, ImageCrop } from "@agentic-office/types";
import { AnchorIdSchema, opt } from "../schemas.ts";
import { LookFlagSchema, type LookFlag } from "./look-flags.ts";
import { PastPlaceFlagSchema, type PastPlaceFlag } from "./past-place.ts";

export { LEAST_PT } from "./past-place.ts";
import { ChartViewSchema, type ChartView } from "./chart-view.ts";
import { FitFactSchema, type FitFact } from "./fit.ts";
import {
  BoxSchema,
  ClassIdSchema,
  DeckDepartureSchema,
  EmuSchema,
  ImageCropSchema,
  PlaceholderNameSchema,
  type DeckDeparture,
  type PhType,
  type PlaceholderName,
} from "./model-values.ts";
import { DeckHeaderSchema, type DeckHeader } from "./header.ts";

export * from "./header.ts";

/** From DocPolicy.deckView, set by the arm file, never by the model. */
export interface DeckViewSwitches {
  /** plain: arm pa-plain. */
  readonly view: "p_a" | "plain";
  /** false: arms pa-noclass and pa-plain: no classes line, no class names, no departures. */
  readonly classes: boolean;
  /** boxes: pa-noflags, no fit, overlap or off-slide flag; coarse: pa-coarse, one of nine places and no box. */
  readonly geometry: "flags" | "boxes" | "coarse";
}
export interface DeckProjection {
  readonly header: DeckHeader;
  readonly lines: readonly SlideLine[];
  /** The whole slides this result prints, in presentation order. */
  readonly slides: readonly SlideView[];
  readonly footer: DeckFooter;
}
export interface SlideLine {
  readonly anchor: AnchorId;
  readonly number: number;
  readonly layout: string;
  readonly title: string | null;
  readonly flags: number;
}
export interface SlideView {
  readonly anchor: AnchorId;
  readonly number: number;
  readonly layout: string;
  readonly section: string | null;
  readonly hidden: boolean;
  readonly transition: string | null;
  readonly pieces: readonly PieceView[];
  readonly notes: { readonly anchor: AnchorId; readonly paragraphs: readonly ParagraphView[] };
}
/** What the plain view prints of a piece's file record: its element, p:cNvPr id and name, and placeholder. */
export interface PieceFile {
  /** "sp", "pic", "graphicFrame", "grpSp", "cxnSp" */
  readonly element: string;
  readonly id: number;
  readonly name: string;
  readonly placeholder: { readonly type: PhType; readonly idx: number } | null;
}
export interface PieceView {
  readonly anchor: AnchorId;
  /** "title", "picture \"Culvert photo\"", "group \"Callout\"", "text box", "rounded rectangle" */
  readonly label: string;
  readonly placeholder: PlaceholderName | null;
  /** Printed only where it is not the obvious class for its role. */
  readonly klass: ClassId | null;
  readonly box: Box | null;
  /** One of nine places by thirds of the slide: "upper left". */
  readonly coarse: string;
  readonly fit: FitFact | null;
  readonly flags: readonly DeckFlag[];
  readonly units: readonly UnitView[];
  readonly children: readonly PieceView[];
  readonly table:
    | readonly (readonly { readonly anchor: AnchorId; readonly text: string }[])[]
    | null;
  readonly kept: string | null;
  readonly alt: string | null;
  /** "crop left 10% right 10%", "autofit off", "builds one bullet at a time" */
  readonly facts: readonly string[];
  readonly file: PieceFile;
  /** What a chart piece draws; null for any other piece. */
  readonly chart: ChartView | null;
}
/** anchor null: the box stands for it. bullets: the level-1 bullets, null for plain paragraphs. */
export interface UnitView {
  readonly anchor: AnchorId | null;
  readonly bullets: number | null;
  readonly paragraphs: readonly ParagraphView[];
}
/** anchor null: its piece or cell stands for it. bullet: the character drawn, null for none. */
export interface ParagraphView {
  readonly anchor: AnchorId | null;
  readonly level: number;
  readonly bullet: string | null;
  readonly text: string;
  readonly flags: readonly DeckFlag[];
}
export type DeckFlag =
  | { readonly flag: "departs"; readonly departure: DeckDeparture }
  /**
   * Measured metrics only. What keeps its words inside: `pt`, the largest text size they fit at, of words of several
   * sizes the smallest with the largest as `upTo`, and `paras`, its last paragraphs on another slide; each null where
   * none does, absent where not measured. `blank`: its empty last lines, which push the words of a body held at its
   * middle or foot out, where the words fit without them.
   */
  | {
      readonly flag: "overflows";
      readonly by: Emu;
      readonly needs: Emu;
      readonly pt?: number | null | undefined;
      readonly upTo?: number | undefined;
      readonly paras?: number | null | undefined;
      readonly blank?: number | undefined;
    }
  | {
      readonly flag: "may_overflow";
      readonly by: Emu | null;
      readonly why: "near_edge" | "approximate";
    }
  /**
   * covers: this piece is in front, opaque, over the other's text. inside: which edge of the other it clears soonest and
   * how far it has to go, where one of the two stands within the other and the length they share is less than that.
   */
  | {
      readonly flag: "overlaps";
      readonly other: AnchorId;
      readonly w: Emu;
      readonly h: Emu;
      readonly covers: boolean;
      readonly inside?: { readonly side: "left" | "right" | "top" | "bottom"; readonly by: Emu } | undefined;
    }
  | {
      readonly flag: "off_slide";
      readonly side: "left" | "right" | "top" | "bottom";
      readonly by: Emu;
      readonly wholly: boolean;
    }
  /** A placeholder with no text: a viewer sees nothing, the editor shows its prompt. */
  | { readonly flag: "empty_placeholder" }
  /**
   * A picture drawn at another aspect than its image's: `by` times wider (or taller) than the image. `crop`: what to
   * cut off the image, in thousandths of a percent, so that its frame draws it at its own. `fits`: the width of one
   * drawn wide, or the height of one drawn tall, that draws all it shows so; absent on a turned one.
   */
  | {
      readonly flag: "stretched";
      readonly by: number;
      readonly wide: boolean;
      readonly crop?: ImageCrop;
      readonly fits?: Emu;
    }
  /** A stored shrink of `pct` percent that draws the box's smallest words at `pt`, under a reader's floor. */
  | { readonly flag: "shrunk_small"; readonly pct: number; readonly pt: number }
  | PastPlaceFlag
  | LookFlag;
/** The END line's facts: complete, or the call that reads the rest. */
export interface DeckFooter {
  readonly complete: boolean;
  readonly shown: number;
  readonly of: number;
  /** The read that prints the next slides, as deck.read's input, flagged when this read was; null when complete. */
  readonly next: { readonly slides: string; readonly flagged?: true } | null;
}
export const DeckViewSwitchesSchema: Schema<DeckViewSwitches> = z.strictObject({
  view: z.enum(["p_a", "plain"]),
  classes: z.boolean(),
  geometry: z.enum(["flags", "boxes", "coarse"]),
});
const n = z.number().int().min(0);
const slideNumber = z.number().int().min(1);
export const DeckFlagSchema: Schema<DeckFlag> = z.union([
  z.discriminatedUnion("flag", [
    z.strictObject({ flag: z.literal("departs"), departure: DeckDepartureSchema }),
    z.strictObject({
      flag: z.literal("overflows"),
      by: EmuSchema,
      needs: EmuSchema,
      pt: z.optional(z.nullable(z.number().positive())),
      upTo: opt(z.number().positive()),
      paras: z.optional(z.nullable(z.number().int().min(1))),
      blank: z.optional(z.number().int().min(1)),
    }),
    z.strictObject({
      flag: z.literal("may_overflow"),
      by: z.nullable(EmuSchema),
      why: z.enum(["near_edge", "approximate"]),
    }),
    z.strictObject({
      flag: z.literal("overlaps"),
      other: AnchorIdSchema,
      w: EmuSchema,
      h: EmuSchema,
      covers: z.boolean(),
      inside: opt(z.strictObject({ side: z.enum(["left", "right", "top", "bottom"]), by: EmuSchema })),
    }),
    z.strictObject({
      flag: z.literal("off_slide"),
      side: z.enum(["left", "right", "top", "bottom"]),
      by: EmuSchema,
      wholly: z.boolean(),
    }),
    z.strictObject({ flag: z.literal("empty_placeholder") }),
    z.strictObject({ flag: z.literal("stretched"), by: z.number().min(1), wide: z.boolean(), crop: opt(ImageCropSchema), fits: opt(EmuSchema) }),
    z.strictObject({
      flag: z.literal("shrunk_small"),
      pct: z.number().positive(),
      pt: z.number().positive(),
    }),
  ]),
  PastPlaceFlagSchema,
  LookFlagSchema,
]);
export const ParagraphViewSchema: Schema<ParagraphView> = z.strictObject({
  anchor: z.nullable(AnchorIdSchema),
  level: z.number().int().min(1).max(9),
  bullet: z.nullable(z.string()),
  text: z.string(),
  flags: z.array(DeckFlagSchema),
});
export const UnitViewSchema: Schema<UnitView> = z.strictObject({
  anchor: z.nullable(AnchorIdSchema),
  bullets: z.nullable(n),
  paragraphs: z.array(ParagraphViewSchema),
});
const PH_TYPES = [
  "title",
  "ctrTitle",
  "subTitle",
  "body",
  "obj",
  "chart",
  "tbl",
  "clipArt",
  "dgm",
  "media",
  "pic",
  "dt",
  "ftr",
  "sldNum",
  "hdr",
  "sldImg",
] as const;
export const PieceFileSchema: Schema<PieceFile> = z.strictObject({
  element: z.string(),
  id: n,
  name: z.string(),
  placeholder: z.nullable(z.strictObject({ type: z.enum(PH_TYPES), idx: n })),
});
export const PieceViewSchema: Schema<PieceView> = z.lazy(() =>
  z.strictObject({
    anchor: AnchorIdSchema,
    label: z.string(),
    placeholder: z.nullable(PlaceholderNameSchema),
    klass: z.nullable(ClassIdSchema),
    box: z.nullable(BoxSchema),
    coarse: z.string(),
    fit: z.nullable(FitFactSchema),
    flags: z.array(DeckFlagSchema),
    units: z.array(UnitViewSchema),
    children: z.array(PieceViewSchema),
    table: z.nullable(
      z.array(z.array(z.strictObject({ anchor: AnchorIdSchema, text: z.string() }))),
    ),
    kept: z.nullable(z.string()),
    alt: z.nullable(z.string()),
    facts: z.array(z.string()),
    file: PieceFileSchema,
    chart: z.nullable(ChartViewSchema),
  }),
);
export const SlideLineSchema: Schema<SlideLine> = z.strictObject({
  anchor: AnchorIdSchema,
  number: slideNumber,
  layout: z.string(),
  title: z.nullable(z.string()),
  flags: n,
});
export const SlideViewSchema: Schema<SlideView> = z.strictObject({
  anchor: AnchorIdSchema,
  number: slideNumber,
  layout: z.string(),
  section: z.nullable(z.string()),
  hidden: z.boolean(),
  transition: z.nullable(z.string()),
  pieces: z.array(PieceViewSchema),
  notes: z.strictObject({ anchor: AnchorIdSchema, paragraphs: z.array(ParagraphViewSchema) }),
});
export const DeckFooterSchema: Schema<DeckFooter> = z.strictObject({
  complete: z.boolean(),
  shown: n,
  of: n,
  next: z.nullable(z.strictObject({ slides: z.string(), flagged: opt(z.literal(true)) })),
});
export const DeckProjectionSchema: Schema<DeckProjection> = z.strictObject({
  header: DeckHeaderSchema,
  lines: z.array(SlideLineSchema),
  slides: z.array(SlideViewSchema),
  footer: DeckFooterSchema,
});
