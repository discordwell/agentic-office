// Another image in a picture's place, asked by the picture's own line: ended with a file, `{a1b2c3} picture "Pier" · x …
// h 2.00: shelves.png`, or named by another picture of the deck or by a file, `picture "shelves.png"` where it read
// `picture "pier.png"`, so that two photos change places by their names. The picture keeps its frame, its border, its
// order and its link. The image fills the frame, cropped where its sides are in another proportion; a small one, a logo
// or an icon, is fitted whole.
import { plainOf, type PieceNode, type SlideSize } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change } from "./change.ts";
import { cropOfNew } from "./diff-crop.ts";
import type { Source } from "./whole-copy.ts";

/** The share of the slide under which a picture is a logo or an icon; under the second, one whose image is a photo's file. */
const SMALL = 0.04;
const SMALL_PHOTO = 0.015;
const FILE = /\.(?:png|jpe?g|gif|bmp|tiff?|webp|heic|svg|emf|wmf)$/iu;
/** A name PowerPoint or another program gave, which says nothing of the picture. */
const GIVEN = /^(?:Picture|Image|Grafik|Bild) \d+$/u;

/** The name a picture's line gives in quotes; null for one that gives none, and for any other piece. */
export const pictureNamed = (p: PieceNode): string | null => /(?:^| · )picture "(.+?)"(?= · |$)/u.exec(p.label)?.[1] ?? null;

/** The name a new picture's line gives it; null for one a program gives, or none. */
export const newName = (p: PieceNode): string | null => {
  const name = pictureNamed(p);
  return name === null || GIVEN.test(name) ? null : name;
};

/** The image file a picture's line names in its quotes; null where the name is none of a file. */
export const fileInName = (p: PieceNode): string | null => {
  const name = pictureNamed(p);
  return name !== null && FILE.test(name) ? name : null;
};

export interface ImageCtx {
  /** The picture keeps its frame and the words it says, whatever its new image is (DocPolicy.onlyAsked). */
  readonly onlyAsked: boolean;
  readonly slide: string;
  readonly sources: readonly Source[];
}

/** The file a picture's line asks for in its place, or the picture of the deck whose image it asks for. */
export type ImageAsked = { readonly image: string } | { readonly of: Source };

/** What the line of a picture that was there asks for in its place; null for nothing, and for any other piece. */
export function imageAsked(c: ImageCtx, base: PieceNode, now: PieceNode): ImageAsked | null {
  if (!(/^picture\b/u.test(base.label) || pictureNamed(base) !== null) || base.text !== null) return null;
  const file = now.text?.trim() ?? "";
  if (file !== "") return { image: file };
  const name = pictureNamed(now);
  if (name === null || name === pictureNamed(base)) return null;
  const held = c.sources.filter((s) => s.anchor !== base.anchor && pictureNamed(s.piece) === name);
  // Programs name pictures afresh on every slide, "Picture 4": such a name is one of this slide's alone.
  const of = held.find((s) => s.slide.anchor === c.slide) ?? (FILE.test(name) ? held[0] : undefined);
  if (of !== undefined) return { of };
  return FILE.test(name) ? { image: name } : null;
}

const small = (p: PieceNode, size: SlideSize | null, file: string): boolean =>
  p.box !== null && size !== null && p.box.w * p.box.h < (/\.jpe?g$/iu.test(file) ? SMALL_PHOTO : SMALL) * size.w * size.h;

/** The name the picture has with its new image: the one its line gives it anew, else the file's where the old one said a file's or nothing. */
function renamed(base: PieceNode, now: PieceNode, file: string): string | null {
  const [was, is] = [pictureNamed(base), pictureNamed(now)];
  if (is !== null && is !== was) return is;
  return was === null || GIVEN.test(was) || FILE.test(was) ? (file.split(/[\\/]/u).at(-1) ?? file) : null;
}

/**
 * That change with the picture's alt text: the old one kept where the line under it still says it, or, with the image
 * of another picture of the deck, that one's.
 */
export function newImage(
  at: At,
  on: { readonly anchor: string; readonly expect: string; readonly slide: string; readonly size: SlideSize | null; readonly onlyAsked: boolean },
  asked: ImageAsked,
  base: PieceNode,
  now: PieceNode,
): Change {
  const { anchor, expect, slide, size, onlyAsked } = on;
  const was = base.alt?.text ?? "";
  const typed = now.alt?.text ?? "";
  const its = "of" in asked && typed === was ? (asked.of.piece.alt?.text ?? "") : "";
  const is = its === "" ? typed : its;
  const [image, what] =
    "of" in asked
      ? [{ from: asked.of.anchor }, `the image of ${pictureNamed(asked.of.piece) ?? ""} {${asked.of.anchor}}`]
      : [{ image: asked.image }, asked.image];
  // What another program finds the picture by stays, where the edit asks for no other name.
  const name = "of" in asked ? pictureNamed(now) : onlyAsked ? null : renamed(base, now, asked.image);
  const made = change(
    at,
    `{${anchor}} picture: ${what} in its place${is === was ? "" : `, its alt text ${q(is)}`}`,
    "deck.picture",
    {
      ...{ anchor, expect, ...image },
      ...(name === null ? {} : { name }),
      ...{ fit: !onlyAsked && small(base, size, "of" in asked ? (pictureNamed(asked.of.piece) ?? "") : asked.image) ? "fit" : "fill", ...cropOfNew(base, now), alt: is === was && (was !== "" || onlyAsked) ? "keep" : plainOf(is) },
    },
    [anchor],
    slide,
  );
  return is !== was || was === "" || onlyAsked ? made : { ...made, then: `its alt text still says ${q(was)}: write what this image shows` };
}
