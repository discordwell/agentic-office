// Another image in a picture's place, asked by the picture's own line ended with a file: `{a1b2c3} picture "Pier" · x …
// h 2.00: shelves.png`. The picture keeps its frame, its border, its order and its link. The image fills the frame,
// cropped where its sides are in another proportion; a small one, a logo or an icon, is fitted whole.
import { plainOf, type PieceNode, type SlideSize } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change } from "./change.ts";

/** The share of the slide under which a picture is a logo or an icon. */
const SMALL = 0.04;

/** The file the line of a picture that was there ends with; null for a line that names none, and for any other piece. */
export function imageAsked(base: PieceNode, now: PieceNode): string | null {
  const file = now.text?.trim() ?? "";
  return /^picture\b/u.test(base.label) && base.text === null && file !== "" ? file : null;
}

const small = (p: PieceNode, size: SlideSize | null): boolean =>
  p.box !== null && size !== null && p.box.w * p.box.h < SMALL * size.w * size.h;

/** That change with the picture's alt text, the old one kept where the line under it still says it. */
export function newImage(
  at: At,
  on: { readonly anchor: string; readonly expect: string; readonly slide: string; readonly size: SlideSize | null },
  image: string,
  base: PieceNode,
  now: PieceNode,
): Change {
  const [was, is] = [base.alt?.text ?? "", now.alt?.text ?? ""];
  const { anchor, expect, slide, size } = on;
  const made = change(
    at,
    `{${anchor}} picture: ${image} in its place${is === was ? "" : `, its alt text ${q(is)}`}`,
    "deck.picture",
    { anchor, expect, image, fit: small(base, size) ? "fit" : "fill", alt: is === was && was !== "" ? "keep" : plainOf(is) },
    [anchor],
    slide,
  );
  return is !== was || was === "" ? made : { ...made, then: `its alt text still says ${q(was)}: write what this image shows` };
}
