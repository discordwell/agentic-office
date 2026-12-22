// The deck tools' wire schemas; deck-shared-inputs.ts holds the shared text tools' deck forms. Each is one flat
// object at the root with no root combinator, so every model API accepts it. Unknown fields are refused
// here.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { DECK_NUMBERS, type DeckNumbers } from "@agentic-office/types";
import { NewBulletSchema, opt } from "../schemas.ts";
import { ChartFillSchema, type DeckChartFill } from "./deck-chart-inputs.ts";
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
export interface DeckPlaceInput {
  readonly doc?: string;
  readonly base: number;
  readonly targets: readonly { readonly anchor: string; readonly expect: string }[];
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
  /** A text of several paragraphs is a list of them; `fit`: the row's words made smaller together until all fit. */
  readonly row?: { readonly add: readonly (string | readonly string[])[]; readonly fit?: boolean };
  /**
   * Alone, with one target: a copy of it at this box, in its group, holding `text`, else its own words, drawn right in
   * front of the piece `over` names, else of the target. `grow`: its group's box grows to hold it.
   */
  readonly copy?: {
    readonly x: Length;
    readonly y: Length;
    readonly w: Length;
    readonly h: Length;
    readonly text?: string | readonly string[];
    readonly over?: string;
    readonly grow?: boolean;
  };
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
/** Exactly one verb field per op: add, duplicate, move, delete, hide, unhide, layout or placeholder. */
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
    readonly layout?: string;
    readonly to?: string;
    readonly after?: string;
    readonly expect?: string;
    readonly section?: string;
    readonly notes?: string;
    readonly links?: "remove";
    readonly master?: string;
    readonly fill?: DeckFill;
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
/** alt absent: alt_text_needed when the old picture has alt text. */
export interface DeckPictureInput {
  readonly doc?: string;
  readonly base: number;
  readonly targets?: readonly {
    readonly anchor: string;
    readonly expect: string;
    readonly image?: string;
    readonly alt?: string;
    readonly altTitle?: string;
    readonly fit?: "fill" | "fit";
    readonly aspect?: "fit" | "fill";
  }[];
  /** New pictures, each at its own aspect. */
  readonly add?: readonly {
    readonly slide: string;
    readonly image: string;
    readonly alt: string;
    readonly at?: {
      readonly x: Length;
      readonly y: Length;
      readonly w: Length;
      readonly h: Length;
    };
  }[];
  readonly note?: string;
}
export interface DeckLookInput {
  readonly font?: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string;
  readonly fill?: string | null;
  readonly align?: string;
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
    readonly master?: string;
    readonly file?: {
      readonly title?: string;
      readonly author?: string;
      readonly language?: string;
      /** The slides' width and height. */
      readonly size?: { readonly w: Length; readonly h: Length };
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
  return z.strictObject({
    doc,
    base,
    targets: z.array(t),
    member: opt(z.boolean()),
    move: opt(z.strictObject({ dx: opt(length), dy: opt(length), x: opt(length), y: opt(length) })),
    size: opt(z.strictObject({ w: opt(length), h: opt(length), keepAspect: opt(z.boolean()) })),
    align: opt(z.enum(["left", "center", "right", "top", "middle", "bottom"])),
    to: opt(z.enum(["selection", "slide"])),
    distribute: opt(z.enum(["horizontal", "vertical"])),
    order: opt(z.enum(["front", "back", "forward", "backward"])),
    row: opt(z.strictObject({ add: z.array(words), fit: opt(z.boolean()) })),
    copy: opt(
      z.strictObject({
        x: length,
        y: length,
        w: length,
        h: length,
        text: opt(words),
        over: opt(z.string()),
        grow: opt(z.boolean()),
      }),
    ),
    note,
  });
}
export const DeckPlaceInputSchema: Schema<DeckPlaceInput> = placeSchema(target);
/** pa-expect-optional: a target's label guard may be left out. */
export const DeckPlaceInputExpectOptionalSchema: Schema<
  Omit<DeckPlaceInput, "targets"> & {
    readonly targets: readonly { readonly anchor: string; readonly expect?: string }[];
  }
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
const pictureFields = {
  anchor: z.string(),
  image: opt(z.string()),
  alt: opt(z.string()),
  altTitle: opt(z.string()),
  fit: opt(z.enum(["fill", "fit"])),
  aspect: opt(z.enum(["fit", "fill"])),
};
const pictureAdd = opt(
  z.array(
    z.strictObject({
      slide: z.string(),
      image: z.string(),
      alt: z.string(),
      at: opt(z.strictObject({ x: length, y: length, w: length, h: length })),
    }),
  ),
);
export const DeckPictureInputSchema: Schema<DeckPictureInput> = z.strictObject({
  doc,
  base,
  targets: opt(z.array(z.strictObject({ ...pictureFields, expect: z.string() }))),
  add: pictureAdd,
  note,
});
/** pa-expect-optional. */
export const DeckPictureInputExpectOptionalSchema: Schema<
  Omit<DeckPictureInput, "targets"> & {
    readonly targets?: readonly (Omit<
      NonNullable<DeckPictureInput["targets"]>[number],
      "expect"
    > & {
      readonly expect?: string;
    })[];
  }
> = z.strictObject({
  doc,
  base,
  targets: opt(z.array(z.strictObject({ ...pictureFields, expect: opt(z.string()) }))),
  add: pictureAdd,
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
const look = z.strictObject({
  font: opt(z.string()),
  size: opt(z.number()),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  underline: opt(z.boolean()),
  color: opt(z.string()),
  fill: opt(z.nullable(z.string())),
  align: opt(z.enum(["left", "center", "right", "justify"])),
  bullet: opt(z.string()),
});
const fileKeys = z.strictObject({
  title: opt(z.string()),
  author: opt(z.string()),
  language: opt(z.string()),
  size: opt(z.strictObject({ w: length, h: length })),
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
