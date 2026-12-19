// One projection value of a deck, from which P-A and the plain control are rendered, so the tools, the CLI and the
// tests cannot drift apart. @agentic-office/contracts/deck-view renders it.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type {
  AnchorId,
  Box,
  ClassId,
  DraftRev,
  Emu,
  FileId,
  ThemeSlot,
} from "@agentic-office/types";
import { PersonChangeNoteSchema, type PersonChangeNote } from "../projection.ts";
import { AnchorIdSchema, DraftRevSchema, FileIdSchema, opt } from "../schemas.ts";
import { LookFlagSchema, type LookFlag } from "./look-flags.ts";
import { PastPlaceFlagSchema, type PastPlaceFlag } from "./past-place.ts";
import { ChartViewSchema, type ChartView } from "./chart-view.ts";
import { FitFactSchema, FontShownSchema, type FitFact, type FontShown } from "./fit.ts";
import {
  BoxSchema,
  ClassIdSchema,
  DeckDepartureSchema,
  EmuSchema,
  PlaceClassSchema,
  PlaceholderNameSchema,
  ThemeSlotSchema,
  type DeckDeparture,
  type HiddenDeckFact,
  type PhType,
  type PlaceClass,
  type PlaceholderName,
} from "./model-values.ts";
import { DeckFilePropsSchema, type DeckFileProps } from "./file-props.ts";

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
export interface DeckHeader {
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  /** "13.33 × 7.50 in (16:9)" */
  readonly size: string;
  /** One per master in use, in p:sldMasterIdLst order; one master prints with no master label. */
  readonly themes: readonly {
    readonly master: string;
    readonly name: string;
    readonly heading: FontShown;
    readonly body: FontShown;
    readonly colors: readonly { readonly slot: ThemeSlot; readonly rgb: string }[];
    readonly slides: number;
  }[];
  /**
   * use: what a starter's layout is for; absent on any other deck's. footers: its slide number, date and footer
   * placeholders, which a new slide of it takes as it places them and no line fills; absent for none.
   */
  readonly layouts: readonly {
    readonly name: string;
    readonly placeholders: readonly PlaceholderName[];
    readonly slides: number;
    readonly use?: string;
    readonly footers?: readonly PlaceholderName[];
  }[];
  readonly otherLayouts: number;
  /** from and to null: a section that holds no slides. */
  readonly sections: readonly {
    readonly name: string;
    readonly from: number | null;
    readonly to: number | null;
  }[];
  /** reach: "4 slides", "on 3 slides", or "" when the line prints none (the golden README's rules). */
  readonly classes: readonly {
    readonly id: ClassId;
    readonly label: string;
    readonly source: string;
    readonly reach: string;
  }[];
  /** Only those whose source is habit. */
  readonly places: readonly PlaceClass[];
  readonly flagged: { readonly count: number; readonly slides: readonly number[] };
  /** "1 chart (slide 5)" */
  readonly kept: readonly string[];
  readonly hidden: readonly HiddenFactView[];
  /** The deck's slides whose notes hold text, whichever slides a result prints ("notes on 2 slides"). */
  readonly notes: number;
  readonly changedSinceBase: readonly PersonChangeNote[];
  /** The session's other files, by name: what deck_picture's `image` takes. */
  readonly attachments: readonly string[];
  readonly properties: DeckFileProps | null;
  /** The words a starter's layouts' footer placeholders hold, which a slide made from them shows; absent for none. */
  readonly footer?: string;
}
/** The projection maps a SlideKey and an spTree path to these. */
export interface HiddenFactView {
  readonly kind: HiddenDeckFact["kind"];
  readonly slide: number | null;
  readonly anchor: AnchorId | null;
  readonly detail: string | null;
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
  /** "cropped to the frame", "autofit off", "builds one bullet at a time" */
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
  /** Measured metrics only. */
  | { readonly flag: "overflows"; readonly by: Emu; readonly needs: Emu }
  | {
      readonly flag: "may_overflow";
      readonly by: Emu | null;
      readonly why: "near_edge" | "approximate";
    }
  /** covers: this piece is in front, opaque, over the other's text. */
  | {
      readonly flag: "overlaps";
      readonly other: AnchorId;
      readonly w: Emu;
      readonly h: Emu;
      readonly covers: boolean;
    }
  | {
      readonly flag: "off_slide";
      readonly side: "left" | "right" | "top" | "bottom";
      readonly by: Emu;
      readonly wholly: boolean;
    }
  /** A placeholder with no text: a viewer sees nothing, the editor shows its prompt. */
  | { readonly flag: "empty_placeholder" }
  /** A picture drawn at another aspect than its image's: `by` times wider (or taller) than the image. */
  | { readonly flag: "stretched"; readonly by: number; readonly wide: boolean }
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
    z.strictObject({ flag: z.literal("overflows"), by: EmuSchema, needs: EmuSchema }),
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
    }),
    z.strictObject({
      flag: z.literal("off_slide"),
      side: z.enum(["left", "right", "top", "bottom"]),
      by: EmuSchema,
      wholly: z.boolean(),
    }),
    z.strictObject({ flag: z.literal("empty_placeholder") }),
    z.strictObject({ flag: z.literal("stretched"), by: z.number().min(1), wide: z.boolean() }),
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
const HIDDEN_KINDS = [
  "hidden_slide",
  "hidden_piece",
  "off_slide_text",
  "invisible_text",
  "macros",
  "external_link",
] as const;
export const HiddenFactViewSchema: Schema<HiddenFactView> = z.strictObject({
  kind: z.enum(HIDDEN_KINDS),
  slide: z.nullable(slideNumber),
  anchor: z.nullable(AnchorIdSchema),
  detail: z.nullable(z.string()),
});
export const DeckHeaderSchema: Schema<DeckHeader> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  draft: DraftRevSchema,
  size: z.string(),
  themes: z.array(
    z.strictObject({
      master: z.string(),
      name: z.string(),
      heading: FontShownSchema,
      body: FontShownSchema,
      colors: z.array(z.strictObject({ slot: ThemeSlotSchema, rgb: z.string() })),
      slides: n,
    }),
  ),
  layouts: z.array(
    z.strictObject({
      name: z.string(),
      placeholders: z.array(PlaceholderNameSchema),
      slides: n,
      use: opt(z.string()),
      footers: opt(z.array(PlaceholderNameSchema)),
    }),
  ),
  otherLayouts: n,
  sections: z.array(
    z.strictObject({
      name: z.string(),
      from: z.nullable(slideNumber),
      to: z.nullable(slideNumber),
    }),
  ),
  classes: z.array(
    z.strictObject({ id: ClassIdSchema, label: z.string(), source: z.string(), reach: z.string() }),
  ),
  places: z.array(PlaceClassSchema),
  flagged: z.strictObject({ count: n, slides: z.array(slideNumber) }),
  kept: z.array(z.string()),
  hidden: z.array(HiddenFactViewSchema),
  notes: n,
  changedSinceBase: z.array(PersonChangeNoteSchema),
  attachments: z.array(z.string()),
  properties: z.nullable(DeckFilePropsSchema),
  footer: opt(z.string()),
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
