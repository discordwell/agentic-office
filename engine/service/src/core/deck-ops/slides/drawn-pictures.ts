// A picture the layouts draw changed on every one of them: another image in its place, fitted into the box it had there
// and at the side it stood on, another alt text, or the picture taken off.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Box, Emu, SetDrawnPicture } from "@agentic-office/types";
import { relType } from "../../deck-write/parts.ts";
import { fitted, imageFile, mediaFor, nameOfFile, picturePrefixes, pictureXml } from "../../deck-write/picture-file.ts";
import { dropUnnamed } from "../../deck-write/unnamed-rels.ts";
import { drawnPictures } from "../../pieces/drawn-pictures.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import { pieceSplices } from "../look/write-pieces.ts";
import { fault, type SlideChain } from "./chain.ts";
import { invalid } from "./resolve.ts";

/** The new image's box in the old one's: at the side of the slide the old one stands on. */
function sided(was: Box, px: { readonly w: number; readonly h: number }, wide: number): Box {
  const b = fitted(was, px);
  const x = was.x + was.w / 2 > wide / 2 ? was.x + was.w - b.w : was.x;
  return { ...b, x: x as Emu };
}

export function setDrawnPicture(chain: SlideChain, op: SetDrawnPicture, index: number): RefusalReason | null {
  const { deck, doc } = chain.state;
  const drawn = drawnPictures(deck).find((d) => d.anchor === op.picture);
  if (drawn === undefined) return invalid(`ops[${index}].picture`, `no layout draws a picture {${op.picture}}`, "the anchor of one a layout draws");
  const img = op.image === undefined ? null : imageFile(chain.ctx.images, op.image);
  if (img !== null && "code" in img) return img;
  const plan = chain.plan();
  const media = img === null ? null : mediaFor(doc, plan, chain.used(), img);
  for (const { part, piece } of drawn.at) {
    const t = plan.tokens(part);
    const range = elementRange(t, piece.src.token);
    let splices: XmlSplice[];
    if (img !== null && media !== null) {
      const prefixes = picturePrefixes(t);
      if (prefixes === null) return fault(`prefixes of ${part}`);
      const rel = plan.relate(part, relType("image"), { part: media });
      const text = pictureXml(prefixes, { id: piece.fileId, name: nameOfFile(img.name), alt: op.alt ?? drawn.alt, rel, box: sided(piece.box, img.px, deck.size.cx), ph: null, userDrawn: true });
      splices = [{ ...range, text }];
    } else if (op.alt === undefined) splices = [{ ...range, text: "" }];
    else splices = pieceSplices(t, { piece, alt: op.alt });
    for (const s of splices) plan.splice(part, s);
    if (op.alt === undefined || img !== null) dropUnnamed(plan, part, splices);
  }
  const s = chain.step(plan);
  return s.ok ? null : s.reason;
}
