// The deck header of a projection: the deck's size, themes, layouts, sections, classes, places, flags and the facts
// kept or hidden, as the tools, the CLI and the tests read it.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, ClassId, DeckLook, DraftRev, FileId, ThemeSlot } from "@agentic-office/types";
import { PersonChangeNoteSchema, type PersonChangeNote } from "../projection.ts";
import { AnchorIdSchema, DraftRevSchema, FileIdSchema, opt } from "../schemas.ts";
import { FontShownSchema, type FontShown } from "./fit.ts";
import {
  ClassIdSchema,
  PlaceClassSchema,
  PlaceholderNameSchema,
  ThemeSlotSchema,
  type HiddenDeckFact,
  type PlaceClass,
  type PlaceholderName,
} from "./model-values.ts";
import { DeckFilePropsSchema, DeckLookSchema, type DeckFileProps } from "./file-props.ts";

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
    /** The theme's faces for East Asian letters, where it names one. */
    readonly eastAsia?: { readonly heading?: string; readonly body?: string };
    readonly colors: readonly { readonly slot: ThemeSlot; readonly rgb: string }[];
    readonly slides: number;
  }[];
  /**
   * use: what a starter's layout is for; absent on any other deck's. footers: its slide number, date and footer
   * placeholders, which no line fills; absent for none. comes: those of them a new slide of it gets where no slide of
   * the layout is there to copy, those its master's p:hf turns on (never a date); absent for none.
   */
  readonly layouts: readonly {
    readonly name: string;
    readonly placeholders: readonly PlaceholderName[];
    readonly slides: number;
    readonly use?: string;
    readonly footers?: readonly PlaceholderName[];
    readonly comes?: readonly PlaceholderName[];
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
  /** The look of a deck made from the starter, which its one line changes; absent for any other deck. */
  readonly look?: DeckLook;
  /**
   * The words the layouts' or the masters' footer placeholders hold, which a slide made from them shows; absent for
   * none.
   */
  readonly footer?: string;
  /**
   * titles: the title slides, by number, which the deck's footer and slide numbers leave out unless asked. next: which
   * of its footer and slide number a master of the deck turns on for a slide added where no slide of its layout is there
   * to copy. Absent for neither.
   */
  readonly foot?: {
    readonly titles: readonly number[];
    readonly next: readonly ("footer" | "slide number")[];
  };
}
/** The projection maps a SlideKey and an spTree path to these. */
export interface HiddenFactView {
  readonly kind: HiddenDeckFact["kind"];
  readonly slide: number | null;
  readonly anchor: AnchorId | null;
  readonly detail: string | null;
}

const n = z.number().int().min(0);
const slideNumber = z.number().int().min(1);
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
      eastAsia: z.exactOptional(z.strictObject({ heading: z.exactOptional(z.string()), body: z.exactOptional(z.string()) })),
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
      comes: opt(z.array(PlaceholderNameSchema)),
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
  look: opt(DeckLookSchema),
  footer: opt(z.string()),
  foot: opt(
    z.strictObject({
      titles: z.array(slideNumber),
      next: z.array(z.enum(["footer", "slide number"])),
    }),
  ),
});
