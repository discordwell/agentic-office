// The deck tools' wire schemas; deck-shared-inputs.ts holds the shared text tools' deck forms. Each is one flat
// object at the root with no root combinator, so every model API accepts it. Unknown fields are refused
// here.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { DECK_NUMBERS, type DeckLook, type DeckNumbers } from "@agentic-office/types";
import { DeckLookSchema } from "../deck/file-props.ts";
import { NewBulletSchema, opt } from "../schemas.ts";
import { ChartFillSchema, type DeckChartFill } from "./deck-chart-inputs.ts";
import { rowSchema, type RowAdd } from "./deck-row-inputs.ts";
import { DeckFillTableSchema, type DeckFillTable } from "./deck-table-inputs.ts";

export interface DeckReadInput {
  readonly doc?: string;
  /** "4", "2-5", "2,4" or slide anchors. */
  readonly slides?: string;
  readonly layouts?: boolean;
  readonly flagged?: boolean;
  readonly usesLayout?: string;
  /** Words to find icon names for: the result is those names, and nothing of the deck. */
  readonly icons?: string;
}
/** Exactly one of level and move per op. */
export interface DeckBulletsInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly {
    readonly level?: string;
    readonly to?: number;
    readonly alone?: boolean;
    readonly move?: readonly string[];
    readonly expect?: string | readonly string[];
    readonly after?: string;
    readonly before?: string;
    readonly into?: string;
  }[];
  readonly note?: string;
}
/** A number is inches; "2.5cm", "72pt" and "1.5in" are converted. */
export type Length = number | string;
/** Pieces placed: moved, sized, aligned, restacked, added to as a row, or one copied. */
export interface DeckPlaced<T = { readonly anchor: string; readonly expect: string }> {
  readonly targets: readonly T[];
  readonly member?: boolean;
  readonly move?: {
    readonly dx?: Length;
    readonly dy?: Length;
    readonly x?: Length;
    readonly y?: Length;
  };
  readonly size?: { readonly w?: Length; readonly h?: Length; readonly keepAspect?: boolean };
  readonly align?: string;
  readonly to?: "selection" | "slide";
  readonly distribute?: "horizontal" | "vertical";
  readonly order?: string;
  readonly row?: RowAdd<string>;
  /**
   * Alone, with one target: a copy of it at this box, in its group, holding `text`, else its own words, drawn right in
   * front of the piece `over` names, else of the target. `grow`: its group's box grows to hold it.
   * `on`: a slide at whose top level the copy goes whole, a group's members and a table's cells with it.
   */
  readonly copy?: {
    readonly x: Length;
    readonly y: Length;
    readonly w: Length;
    readonly h: Length;
    readonly text?: string | readonly string[];
    readonly over?: string;
    readonly grow?: boolean;
    readonly on?: string;
    /** The copy is this preset shape in the copied one's look, by its name in the file: `diamond`. */
    readonly preset?: string;
  };
}
export interface DeckPlaceInput<T = { readonly anchor: string; readonly expect: string }>
  extends DeckPlaced<T> {
  readonly doc?: string;
  readonly base: number;
  /** Other pieces, each with a place of its own, in the same call: the connectors that join them are led once. */
  readonly also?: readonly DeckPlaced<T>[];
  readonly note?: string;
}
export type DeckFill = Readonly<
  Record<
    string,
    | string
    | readonly (
        | string
        | { readonly text: string; readonly level?: number; readonly bullet?: string }
      )[]
    | DeckFillTable
    | DeckChartFill
  >
>;
/** What a slide's background is of: a colour, an image file, or a picture the deck holds by its media part's name. */
export type DeckGround =
  | { readonly color: string }
  | { readonly image: string }
  | { readonly media: string };
/** Exactly one verb field per op: add, duplicate, move, delete, hide, unhide, background, layout or placeholder. */
export interface DeckSlidesInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly {
    readonly add?: string;
    readonly duplicate?: string;
    readonly move?: string;
    readonly delete?: string;
    readonly hide?: string;
    readonly unhide?: string;
    /** A slide given `ground` as its own background; null takes its own off. */
    readonly background?: string;
    readonly ground?: DeckGround | null;
    readonly layout?: string;
    readonly to?: string;
    readonly after?: string;
    readonly expect?: string;
    readonly section?: string;
    readonly notes?: string;
    readonly links?: "remove";
    readonly master?: string;
    readonly fill?: DeckFill;
    /** The layout's placeholders an added slide is made without, by name. */
    readonly leave?: readonly string[];
    readonly replace?: readonly { readonly expect: string; readonly replace: string }[];
    readonly put?: Readonly<Record<string, string>>;
    /**
     * A slide that takes its layout's placeholder `fill` names, which it lacks, with those words; `before`: the piece
     * it is read before; `replaces`: the slide's text box that goes for it.
     */
    readonly placeholder?: string;
    readonly before?: string;
    readonly replaces?: string;
    /** With `section` and no verb: the slide the section starts at, its new name, or true to delete it. */
    readonly from?: string;
    readonly rename?: string;
    readonly remove?: boolean;
  }[];
  readonly note?: string;
}
/**
 * `lineSpacing` is a multiple of single spacing, `spaceBefore` and `spaceAfter` points. A font, size, color, align or
 * spacing of null takes the target's own off, so its layout's shows again.
 */
export interface DeckLookInput {
  readonly font?: string | null;
  /** The typeface of one script's letters alone: Latin ones, East Asian ones, complex scripts' as Arabic. */
  readonly fonts?: { readonly latin?: string | null; readonly eastAsia?: string | null; readonly complex?: string | null };
  readonly size?: number | null;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string | null;
  readonly fill?: string | null;
  readonly outline?: { readonly pt: number; readonly color: string } | null;
  readonly anchored?: "top" | "middle" | "bottom";
  readonly align?: string | null;
  readonly lineSpacing?: number | null;
  readonly spaceBefore?: number | null;
  readonly spaceAfter?: number | null;
  readonly bullet?: string;
}
/** A theme slot or "heading" or "body", to its value: `theme` the new one, `expect` the one now. */
export type DeckThemeInput = Readonly<Partial<Record<ThemeKey, string>>>;
export interface DeckStyleInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly {
    readonly match?: string | readonly string[];
    readonly set?: DeckLookInput;
    readonly targets?: readonly (
      | { readonly class: string }
      | { readonly anchor: string; readonly expect: string }
    )[];
    readonly theme?: DeckThemeInput;
    readonly expect?: DeckThemeInput;
    readonly departure?: boolean;
    readonly fontAsked?: boolean;
    /** The colours as ao's folder says them (deck.ts set_look). */
    readonly asSaid?: boolean;
    /** How words of several sizes take the set's `size` (deck.ts set_look). */
    readonly upTo?: "in proportion" | number;
    readonly master?: string;
    readonly file?: {
      readonly title?: string;
      readonly author?: string;
      readonly language?: string;
      /** With `language`: words marked in a language other than the deck's main one take it too. */
      readonly allWords?: boolean;
      /** The slides' width and height. */
      readonly size?: { readonly w: Length; readonly h: Length };
      /** The look of a deck made from the starter: its colours, its title slide's graphic and its faces. */
      readonly look?: DeckLook;
    };
    /**
     * The deck's footer words, and which slides show their number: "on" (title slides none), "off" or "on, title
     * slides too"; with `master`, that master's slides alone.
     */
    readonly footers?: { readonly footer?: string; readonly numbers?: DeckNumbers };
  }[];
  readonly note?: string;
}
export interface DeckRenderInput {
  readonly doc?: string;
  readonly slides: string;
}
type ThemeKey =
  | "dk1"
  | "lt1"
  | "dk2"
  | "lt2"
  | "accent1"
  | "accent2"
  | "accent3"
  | "accent4"
  | "accent5"
  | "accent6"
  | "hlink"
  | "folHlink"
  | "heading"
  | "body";

const doc = opt(z.string());
const base = z.number().int().min(0);
const note = opt(z.string());
const length = z.union([z.number(), z.string()]);
const level = z.number().int();
const target = z.strictObject({ anchor: z.string(), expect: z.string() });
const looseTarget = z.strictObject({ anchor: z.string(), expect: opt(z.string()) });

export const DeckReadInputSchema: Schema<DeckReadInput> = z.strictObject({
  doc,
  slides: opt(z.string()),
  layouts: opt(z.boolean()),
  flagged: opt(z.boolean()),
  usesLayout: opt(z.string()),
  icons: opt(z.string()),
});
export const DeckBulletsInputSchema: Schema<DeckBulletsInput> = z.strictObject({
  doc,
  base,
  ops: z.array(
    z.strictObject({
      level: opt(z.string()),
      to: opt(level),
      alone: opt(z.boolean()),
      move: opt(z.array(z.string())),
      expect: opt(z.union([z.string(), z.array(z.string())])),
      after: opt(z.string()),
      before: opt(z.string()),
      into: opt(z.string()),
    }),
  ),
  note,
});
/** A piece's words: one paragraph, or a list of them. */
const words = z.union([z.string(), z.array(z.string())]);
function placeSchema<T>(t: Schema<T>) {
  const placed = {
    targets: z.array(t),
    member: opt(z.boolean()),
    move: opt(z.strictObject({ dx: opt(length), dy: opt(length), x: opt(length), y: opt(length) })),
    size: opt(z.strictObject({ w: opt(length), h: opt(length), keepAspect: opt(z.boolean()) })),
    align: opt(z.enum(["left", "center", "right", "top", "middle", "bottom"])),
    to: opt(z.enum(["selection", "slide"])),
    distribute: opt(z.enum(["horizontal", "vertical"])),
    order: opt(z.enum(["front", "back", "forward", "backward", "listed"])),
    row: opt(rowSchema(z.string(), z.array(words))),
    copy: opt(
      z.strictObject({
        x: length,
        y: length,
        w: length,
        h: length,
        text: opt(words),
        over: opt(z.string()),
        grow: opt(z.boolean()),
        on: opt(z.string()),
        preset: opt(z.string()),
      }),
    ),
  };
  return z.strictObject({ doc, base, ...placed, also: opt(z.array(z.strictObject(placed))), note });
}
export const DeckPlaceInputSchema: Schema<DeckPlaceInput> = placeSchema(target);
/** pa-expect-optional: a target's label guard may be left out. */
export const DeckPlaceInputExpectOptionalSchema: Schema<
  DeckPlaceInput<{ readonly anchor: string; readonly expect?: string }>
> = placeSchema(looseTarget);
const fillItem = z.union([
  z.string(),
  z.strictObject({ text: z.string(), level: opt(level), bullet: opt(NewBulletSchema) }),
]);
export const DeckSlidesInputSchema: Schema<DeckSlidesInput> = z.strictObject({
  doc,
  base,
  ops: z.array(
    z.strictObject({
      add: opt(z.string()),
      duplicate: opt(z.string()),
      move: opt(z.string()),
      delete: opt(z.string()),
      hide: opt(z.string()),
      unhide: opt(z.string()),
      background: opt(z.string()),
      ground: opt(
        z.nullable(
          z.union([
            z.strictObject({ color: z.string() }),
            z.strictObject({ image: z.string() }),
            z.strictObject({ media: z.string() }),
          ]),
        ),
      ),
      layout: opt(z.string()),
      to: opt(z.string()),
      after: opt(z.string()),
      expect: opt(z.string()),
      section: opt(z.string()),
      notes: opt(z.string()),
      links: opt(z.literal("remove")),
      master: opt(z.string()),
      fill: opt(
        z.record(
          z.string(),
          z.union([z.string(), z.array(fillItem), DeckFillTableSchema, ChartFillSchema]),
        ),
      ),
      leave: opt(z.array(z.string())),
      replace: opt(z.array(z.strictObject({ expect: z.string(), replace: z.string() }))),
      put: opt(z.record(z.string(), z.string())),
      placeholder: opt(z.string()),
      before: opt(z.string()),
      replaces: opt(z.string()),
      from: opt(z.string()),
      rename: opt(z.string()),
      remove: opt(z.boolean()),
    }),
  ),
  note,
});
const themeKeys = z.strictObject({
  dk1: opt(z.string()),
  lt1: opt(z.string()),
  dk2: opt(z.string()),
  lt2: opt(z.string()),
  accent1: opt(z.string()),
  accent2: opt(z.string()),
  accent3: opt(z.string()),
  accent4: opt(z.string()),
  accent5: opt(z.string()),
  accent6: opt(z.string()),
  hlink: opt(z.string()),
  folHlink: opt(z.string()),
  heading: opt(z.string()),
  body: opt(z.string()),
});
const face = opt(z.nullable(z.string()));
const look = z.strictObject({
  font: face,
  fonts: opt(z.strictObject({ latin: face, eastAsia: face, complex: face })),
  size: opt(z.nullable(z.number())),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  underline: opt(z.boolean()),
  color: opt(z.nullable(z.string())),
  fill: opt(z.nullable(z.string())),
  outline: opt(z.nullable(z.strictObject({ pt: z.number().positive(), color: z.string() }))),
  anchored: opt(z.enum(["top", "middle", "bottom"])),
  align: opt(z.nullable(z.enum(["left", "center", "right", "justify"]))),
  lineSpacing: opt(z.nullable(z.number().positive())),
  spaceBefore: opt(z.nullable(z.number().min(0))),
  spaceAfter: opt(z.nullable(z.number().min(0))),
  bullet: opt(z.string()),
});
const fileKeys = z.strictObject({
  title: opt(z.string()),
  author: opt(z.string()),
  language: opt(z.string()),
  allWords: opt(z.boolean()),
  size: opt(z.strictObject({ w: length, h: length })),
  look: opt(DeckLookSchema),
});
const footerKeys = z.strictObject({
  footer: opt(z.string().min(1)),
  numbers: opt(z.enum(DECK_NUMBERS)),
});
export const DeckStyleInputSchema: Schema<DeckStyleInput> = z.strictObject({
  doc,
  base,
  ops: z.array(
    z.strictObject({
      match: opt(z.union([z.string(), z.array(z.string())])),
      set: opt(look),
      targets: opt(z.array(z.union([z.strictObject({ class: z.string() }), target]))),
      theme: opt(themeKeys),
      expect: opt(themeKeys),
      departure: opt(z.boolean()),
      fontAsked: opt(z.boolean()),
      asSaid: opt(z.boolean()),
      upTo: opt(z.union([z.literal("in proportion"), z.number()])),
      master: opt(z.string()),
      file: opt(fileKeys),
      footers: opt(footerKeys),
    }),
  ),
  note,
});
/** pa-noclass and pa-plain: no `match`, no class targets, no `departure`. */
export const DeckStyleInputNoClassSchema: Schema<DeckStyleInput> = z.strictObject({
  doc,
  base,
  ops: z.array(
    z.strictObject({
      set: opt(look),
      targets: opt(z.array(target)),
      theme: opt(themeKeys),
      expect: opt(themeKeys),
      fontAsked: opt(z.boolean()),
      master: opt(z.string()),
    }),
  ),
  note,
});
export const DeckRenderInputSchema: Schema<DeckRenderInput> = z.strictObject({
  doc,
  slides: z.string(),
});
