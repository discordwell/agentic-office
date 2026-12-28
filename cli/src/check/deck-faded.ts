// A band whose fill runs out into what is behind it before its foot, as one that is white or see-through there does:
// words that go on under it run off no edge that a viewer sees.
import { packagePart } from "@agentic-office/service/core";
import { contrast } from "@agentic-office/service/core/checks";
import { blended } from "@agentic-office/service/core/pml";
import type { Emu } from "@agentic-office/types";
import { paintIn } from "@agentic-office/deck/behind";
import { colorsOf } from "@agentic-office/deck/departs";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import { atFoot } from "@agentic-office/deck/gradient-at";
import { pixelsIn } from "@agentic-office/deck/image-parts";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

/** Below this contrast an edge does not show; a light grey card on white, F0F0F0, has 1.14. */
const UNSEEN = 1.1;

/** Whether the foot of the piece with this anchor does not show, as its gradient fades out there and it has no outline. */
export function fadesOut({ deck, doc }: DrawnDeck, { fit: sf, at: paths }: Slide, anchor: string): boolean {
  const at = sf.all.findIndex(([, path]) => path === paths.get(anchor));
  const [piece, , extent] = sf.all[at] ?? [];
  const colors = colorsOf(deck, deck.slides.indexOf(sf.slide));
  if (piece === undefined || extent === undefined || extent === null || piece.fill !== "gradient" || piece.outline || colors === null) return false;
  const xml = (part: string): string => packagePart(doc, part)?.xml?.text ?? "";
  const foot = atFoot(xml(piece.src.part), piece, colors);
  if (foot.length === 0) return false;
  const { x, y, w, h } = extent.box;
  const middle = { x: (x + w / 2) as Emu, y: (y + h) as Emu, w: 0 as Emu, h: 0 as Emu };
  const { rgb: ground } = paintIn({ deck, doc, xml, pixels: pixelsIn(doc) }, sf, colors)(at, middle, null);
  return ground !== null && foot.every(({ rgb, cover }) => contrast(blended(rgb, cover, ground), ground) < UNSEEN);
}
