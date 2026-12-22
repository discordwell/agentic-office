// deck.picture's wire schema: a picture there is changed, a new one put on a slide or on the slide masters, and a
// master's own pieces changed. One flat object at the root, as every deck tool's.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";
import type { Length } from "./deck-inputs.ts";

/** A picture's box on the slide. */
export interface PictureBox {
  readonly x: Length;
  readonly y: Length;
  readonly w: Length;
  readonly h: Length;
}
/**
 * A new picture on every master, or on those `on` names by label; or a change of the masters' own pieces `pieces`
 * names by anchor, one picture as each master holds it: a new place, a new alt text, or all of them deleted; or the
 * words the masters and layouts draw that read `was`, "" for `words` taking them off; or the picture `drawn` the layouts
 * draw, given another image or alt text, or neither, which takes it off.
 */
export type DeckMasterOp =
  | {
      readonly image: string;
      readonly alt: string;
      readonly at: PictureBox;
      readonly on?: readonly string[];
    }
  | {
      readonly pieces: readonly string[];
      readonly at?: PictureBox;
      readonly alt?: string;
      readonly remove?: true;
    }
  | { readonly was: string; readonly words: string }
  | { readonly drawn: string; readonly image?: string; readonly alt?: string };
/** What is cut off an image at each side, in parts of a hundred of it. */
export interface PictureCrop {
  readonly left?: number;
  readonly top?: number;
  readonly right?: number;
  readonly bottom?: number;
}
/** alt absent: alt_text_needed when the old picture has alt text. */
export interface DeckPictureInput {
  readonly doc?: string;
  readonly base: number;
  readonly targets?: readonly {
    readonly anchor: string;
    readonly expect: string;
    readonly image?: string;
    /** The picture of the deck whose image it takes. */
    readonly from?: string;
    /** Its name in the file. */
    readonly name?: string;
    readonly alt?: string;
    readonly altTitle?: string;
    readonly link?: string;
    readonly fit?: "fill" | "fit";
    readonly aspect?: "fit" | "fill";
    readonly crop?: PictureCrop;
  }[];
  /** New pictures, each at its own aspect. */
  readonly add?: readonly {
    readonly slide: string;
    readonly image: string;
    /** Its name in the file, the image file's where none is sent. */
    readonly name?: string;
    readonly alt: string;
    readonly at?: PictureBox;
    /** "fill": what overhangs the box `at`, which the picture then fills. */
    readonly crop?: PictureCrop | "fill";
    /** The empty placeholder it goes in, by its name on the slide. */
    readonly into?: string;
  }[];
  /** What the slide masters draw under every slide (DeckMasterOp). */
  readonly masters?: readonly DeckMasterOp[];
  readonly note?: string;
}
const length = z.union([z.number(), z.string()]);
const crop = z.strictObject({ left: opt(z.number()), top: opt(z.number()), right: opt(z.number()), bottom: opt(z.number()) });
const box = z.strictObject({ x: length, y: length, w: length, h: length });
const masters = opt(
  z.array(
    z.union([
      z.strictObject({
        image: z.string(),
        alt: z.string(),
        at: box,
        on: opt(z.array(z.string()).min(1)),
      }),
      z.strictObject({
        pieces: z.array(z.string()).min(1),
        at: opt(box),
        alt: opt(z.string()),
        remove: opt(z.literal(true)),
      }),
      z.strictObject({ was: z.string().min(1), words: z.string() }),
      z.strictObject({ drawn: z.string(), image: opt(z.string()), alt: opt(z.string()) }),
    ]),
  ),
);
const doc = opt(z.string());
const base = z.number().int().min(0);
const note = opt(z.string());
const pictureFields = {
  anchor: z.string(),
  image: opt(z.string()),
  from: opt(z.string()),
  name: opt(z.string()),
  alt: opt(z.string()),
  altTitle: opt(z.string()),
  link: opt(z.string()),
  fit: opt(z.enum(["fill", "fit"])),
  aspect: opt(z.enum(["fit", "fill"])),
  crop: opt(crop),
};
const pictureAdd = opt(
  z.array(
    z.strictObject({
      slide: z.string(),
      image: z.string(),
      name: opt(z.string()),
      alt: z.string(),
      at: opt(box),
      crop: opt(z.union([z.literal("fill"), crop])),
      into: opt(z.string().min(1)),
    }),
  ),
);
export const DeckPictureInputSchema: Schema<DeckPictureInput> = z.strictObject({
  doc,
  base,
  targets: opt(z.array(z.strictObject({ ...pictureFields, expect: z.string() }))),
  add: pictureAdd,
  masters,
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
  masters,
  note,
});
