// The deck model's values that the contracts name, as the workbook's model-values.ts does. The model itself is the
// service's (core/pml); outside the core a deck is the opaque OpenDeck of core.ts.
import { z } from "zod";
import { brandedInt, brandedString, type Schema } from "@agentic-office/tools";
import type {
  AnchorId,
  Box,
  ClassId,
  ColorRef,
  Emu,
  ImageCrop,
  MappedSlot,
  PartName,
  SlideKey,
  ThemeSlot,
} from "@agentic-office/types";
import type { Brand } from "@agentic-office/ids";
import { AnchorIdSchema, PartNameSchema, SlideKeySchema } from "../schemas.ts";

export type { ColorRef, MappedSlot, ThemeSlot } from "@agentic-office/types";

/** lumMod, lumOff, tint, shade and alpha as stored, in order. */
export type ColorValue =
  | { readonly slot: ColorRef | "phClr"; readonly mods: readonly string[] }
  | { readonly rgb: string; readonly mods: readonly string[] }
  | { readonly system: string; readonly lastClr: string | null };
/** +mj-lt is { theme: "major", script: "lt" }. */
export type FontRef =
  | { readonly theme: "major" | "minor"; readonly script: "lt" | "ea" | "cs" }
  | { readonly name: string };
export type PieceKind =
  | "text"
  | "picture"
  | "table"
  | "group"
  | "shape"
  | "connector"
  | "chart"
  | "smartart"
  | "media"
  | "ole"
  | "ink"
  | "other";
export type PhType =
  | "title"
  | "ctrTitle"
  | "subTitle"
  | "body"
  | "obj"
  | "chart"
  | "tbl"
  | "clipArt"
  | "dgm"
  | "media"
  | "pic"
  | "dt"
  | "ftr"
  | "sldNum"
  | "hdr"
  | "sldImg";
/** "title", "content", "left", "right heading". */
export type PlaceholderName = Brand<string, "PlaceholderName">;
/** A bullet and its sub-points: a level-2 paragraph belongs to the nearest level-1 item above it. */
export interface BulletItem {
  readonly paragraph: number;
  readonly level: number;
  readonly children: readonly BulletItem[];
}
export type TextRole =
  | "title"
  | "cover.title"
  | "subtitle"
  | "body"
  | "text"
  | "table.header"
  | "table.body"
  | "notes";
/** A colour's ref as written and its rgb as drawn on most members. The last two for shape classes. */
export interface ClassLook {
  readonly face?: { readonly ref: FontRef; readonly name: string };
  readonly sizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly color?: { readonly ref: ColorRef | null; readonly rgb: string };
  readonly align?: string;
  readonly bullet?: string;
  readonly geometry?: string;
  readonly fill?: { readonly ref: ColorRef | null; readonly rgb: string };
}
export interface DeckClass {
  /** "title@Tolvey 2024/Section Header" on a deck of several masters. */
  readonly id: ClassId;
  /** The master whose slides the class covers. */
  readonly master: PartName;
  readonly role: TextRole | "shape";
  readonly level: number;
  readonly look: ClassLook;
  readonly source: Readonly<Partial<Record<keyof ClassLook, "declared" | "habit">>>;
  /** Slides with a member. */
  readonly slides: number;
  /** "heading font, 36 pt, dk2, left" */
  readonly label: string;
}
export interface PlaceClass {
  readonly master: PartName;
  readonly layout: string;
  readonly placeholder: PlaceholderName;
  readonly box: Box;
  readonly source: "declared" | "habit";
  readonly slides: number;
}
/** One per piece or paragraph, every differing property listed. */
export type DeckDeparture =
  | {
      readonly kind: "look_differs";
      readonly at: AnchorId;
      readonly klass: ClassId;
      readonly diffs: readonly {
        readonly prop: keyof ClassLook;
        readonly value: string;
        readonly classValue: string;
      }[];
    }
  /** A placeholder off its place class by more than 0.05 in. */
  | {
      readonly kind: "place_differs";
      readonly at: AnchorId;
      readonly place: Box;
      readonly box: Box;
    }
  /** A hex where the class uses a slot. */
  | {
      readonly kind: "off_theme_color";
      readonly at: AnchorId;
      readonly rgb: string;
      readonly nearest: ColorRef;
    }
  | { readonly kind: "font_not_in_theme"; readonly at: AnchorId; readonly face: string }
  /** A shrink-fit body drawn smaller than its class's usual scale. */
  | {
      readonly kind: "shrunk";
      readonly at: AnchorId;
      readonly scalePct: number;
      readonly classPct: number;
    }
  /** The layout's title left empty and a text box at the top in the title's size or larger. */
  | { readonly kind: "title_in_text_box"; readonly at: AnchorId; readonly emptyTitle: AnchorId };
export type KeptDeckKind =
  | "chart"
  | "chart_workbook"
  | "chart_style"
  | "smartart"
  | "media"
  | "image"
  | "ole"
  | "ink"
  | "comments"
  | "comment_authors"
  | "tags"
  | "vba"
  | "embedded_font"
  | "custom_xml"
  | "handout_master"
  | "notes_master"
  | "pres_props"
  | "view_props"
  | "table_styles"
  | "thumbnail"
  | "doc_props"
  | "other";
/** slides: those whose relationships reach the part. */
export interface KeptDeckPart {
  readonly part: PartName;
  readonly kind: KeptDeckKind;
  readonly slides: readonly SlideKey[];
  readonly description: string;
}
/** piece: the spTree path; the projection prints its anchor. */
export type HiddenDeckFact =
  | { readonly kind: "hidden_slide"; readonly slide: SlideKey }
  | { readonly kind: "hidden_piece"; readonly slide: SlideKey; readonly piece: readonly number[] }
  /** Wholly off the slide: a viewer never sees it. */
  | { readonly kind: "off_slide_text"; readonly slide: SlideKey; readonly piece: readonly number[] }
  | {
      readonly kind: "invisible_text";
      readonly slide: SlideKey;
      readonly piece: readonly number[];
      readonly why: "same_as_fill" | "under_4pt";
    }
  | { readonly kind: "macros"; readonly part: PartName }
  | { readonly kind: "external_link"; readonly target: string };

export const ThemeSlotSchema: Schema<ThemeSlot> = z.enum([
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
]);
export const MappedSlotSchema: Schema<MappedSlot> = z.enum(["tx1", "bg1", "tx2", "bg2"]);
export const ColorRefSchema: Schema<ColorRef> = z.union([ThemeSlotSchema, MappedSlotSchema]);
/** Signed: a piece may sit left of or above the slide. */
const share = z.number().int().max(100_000);
/** What is cut off an image at each side, in thousandths of a percent of it (a:srcRect). */
export const ImageCropSchema: Schema<ImageCrop> = z.strictObject({ l: share, t: share, r: share, b: share });
export const EmuSchema: Schema<Emu> = brandedInt<Emu>(Number.MIN_SAFE_INTEGER);
export const BoxSchema: Schema<Box> = z.strictObject({
  x: EmuSchema,
  y: EmuSchema,
  w: EmuSchema,
  h: EmuSchema,
});
export const ClassIdSchema: Schema<ClassId> = brandedString<ClassId>();
export const PlaceholderNameSchema: Schema<PlaceholderName> = brandedString<PlaceholderName>();
export const FontRefSchema: Schema<FontRef> = z.union([
  z.strictObject({ theme: z.enum(["major", "minor"]), script: z.enum(["lt", "ea", "cs"]) }),
  z.strictObject({ name: z.string() }),
]);
export const PieceKindSchema: Schema<PieceKind> = z.enum([
  "text",
  "picture",
  "table",
  "group",
  "shape",
  "connector",
  "chart",
  "smartart",
  "media",
  "ole",
  "ink",
  "other",
]);
const refAndRgb = z.strictObject({ ref: z.nullable(ColorRefSchema), rgb: z.string() });
export const ClassLookSchema: Schema<ClassLook> = z.strictObject({
  face: z.exactOptional(z.strictObject({ ref: FontRefSchema, name: z.string() })),
  sizePt: z.exactOptional(z.number()),
  bold: z.exactOptional(z.boolean()),
  italic: z.exactOptional(z.boolean()),
  color: z.exactOptional(refAndRgb),
  align: z.exactOptional(z.string()),
  bullet: z.exactOptional(z.string()),
  geometry: z.exactOptional(z.string()),
  fill: z.exactOptional(refAndRgb),
});
const LOOK_PROPS = [
  "face",
  "sizePt",
  "bold",
  "italic",
  "color",
  "align",
  "bullet",
  "geometry",
  "fill",
] as const;
const lookProp = z.enum(LOOK_PROPS);
export const PlaceClassSchema: Schema<PlaceClass> = z.strictObject({
  master: PartNameSchema,
  layout: z.string(),
  placeholder: PlaceholderNameSchema,
  box: BoxSchema,
  source: z.enum(["declared", "habit"]),
  slides: z.number().int().min(0),
});
export const DeckDepartureSchema: Schema<DeckDeparture> = z.discriminatedUnion("kind", [
  z.strictObject({
    kind: z.literal("look_differs"),
    at: AnchorIdSchema,
    klass: ClassIdSchema,
    diffs: z.array(z.strictObject({ prop: lookProp, value: z.string(), classValue: z.string() })),
  }),
  z.strictObject({
    kind: z.literal("place_differs"),
    at: AnchorIdSchema,
    place: BoxSchema,
    box: BoxSchema,
  }),
  z.strictObject({
    kind: z.literal("off_theme_color"),
    at: AnchorIdSchema,
    rgb: z.string(),
    nearest: ColorRefSchema,
  }),
  z.strictObject({ kind: z.literal("font_not_in_theme"), at: AnchorIdSchema, face: z.string() }),
  z.strictObject({
    kind: z.literal("shrunk"),
    at: AnchorIdSchema,
    scalePct: z.number(),
    classPct: z.number(),
  }),
  z.strictObject({
    kind: z.literal("title_in_text_box"),
    at: AnchorIdSchema,
    emptyTitle: AnchorIdSchema,
  }),
]);
export const KeptDeckKindSchema: Schema<KeptDeckKind> = z.enum([
  "chart",
  "chart_workbook",
  "chart_style",
  "smartart",
  "media",
  "image",
  "ole",
  "ink",
  "comments",
  "comment_authors",
  "tags",
  "vba",
  "embedded_font",
  "custom_xml",
  "handout_master",
  "notes_master",
  "pres_props",
  "view_props",
  "table_styles",
  "thumbnail",
  "doc_props",
  "other",
]);
export const KeptDeckPartSchema: Schema<KeptDeckPart> = z.strictObject({
  part: PartNameSchema,
  kind: KeptDeckKindSchema,
  slides: z.array(SlideKeySchema),
  description: z.string(),
});
const path = z.array(z.number().int().min(0));
export const HiddenDeckFactSchema: Schema<HiddenDeckFact> = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("hidden_slide"), slide: SlideKeySchema }),
  z.strictObject({ kind: z.literal("hidden_piece"), slide: SlideKeySchema, piece: path }),
  z.strictObject({ kind: z.literal("off_slide_text"), slide: SlideKeySchema, piece: path }),
  z.strictObject({
    kind: z.literal("invisible_text"),
    slide: SlideKeySchema,
    piece: path,
    why: z.enum(["same_as_fill", "under_4pt"]),
  }),
  z.strictObject({ kind: z.literal("macros"), part: PartNameSchema }),
  z.strictObject({ kind: z.literal("external_link"), target: z.string() }),
]);
