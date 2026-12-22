// set_background: the slide's own p:bg, the first element of its p:cSld (ECMA-376 Part 1, 19.3.1.1): a p:bgPr of one
// colour, or of a picture that covers the slide, stretched past two of its edges alike by a fill rectangle larger than
// the slide (20.1.8.30), as PowerPoint sets such a picture: some viewers read no crop of a background's image. Or that
// element taken off, so that the slide's layout shows its own again. The words of its places that state no colour take
// one that reads on it (ground-ink.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, PartName, SlideGround, SlideOp } from "@agentic-office/types";
import { relType, type PartPlan } from "../../deck-write/parts.ts";
import { imageFile, mediaFor, picturePrefixes } from "../../deck-write/picture-file.ts";
import { fillXml } from "../../deck-write/shapes/xml.ts";
import { SLOTS } from "../../deck-write/shapes/paint.ts";
import { dropUnnamed } from "../../deck-write/unnamed-rels.ts";
import { packageParts, partBytes } from "../../opc/index.ts";
import { pixelSize } from "../../pml/image-size.ts";
import { kid, P } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import { fault, type SlideChain } from "./chain.ts";
import { inkPlaces } from "./ground-ink.ts";
import { invalid, slideAt } from "./resolve.ts";

type Op = Extract<SlideOp, { op: "set_background" }>;
type Prefixes = NonNullable<ReturnType<typeof picturePrefixes>>;
interface Size {
  readonly w: number;
  readonly h: number;
}
interface Picture {
  readonly part: PartName;
  readonly px: Size;
}

const NAMED: ReadonlySet<string> = new Set([...SLOTS, "tx1", "tx2", "bg1", "bg2"]);

function colourXml(a: string, sent: string): string | null {
  if (NAMED.has(sent)) return fillXml(a, { ref: sent });
  const rgb = /^#?([0-9A-Fa-f]{6})$/u.exec(sent)?.[1];
  return rgb === undefined ? null : fillXml(a, { rgb: rgb.toUpperCase() });
}

/** The picture named: a session file as a media part, or one the deck holds. */
function pictureOf(chain: SlideChain, plan: PartPlan, g: Exclude<SlideGround, { color: string }>): Picture | RefusalReason {
  const { doc } = chain.state;
  if ("image" in g) {
    const img = imageFile(chain.ctx.images, g.image);
    return "code" in img ? img : { part: mediaFor(doc, plan, chain.used(), img), px: img.px };
  }
  const part = packageParts(doc).find((p) => p.name === `/ppt/media/${g.media}`)?.name;
  const read = part === undefined ? undefined : partBytes(doc, part);
  const px = read?.ok === true ? pixelSize(read.bytes) : null;
  if (part === undefined || px === null) return { code: "image_unreadable", image: g.media, why: "not_found", files: [] };
  return { part, px };
}

/** How far a picture of this shape runs past the slide's edges to cover it at its own proportions, in thousandths of a percent below nought. */
function past(slide: Size, image: Size): string {
  const across = Math.round(((slide.h * image.w) / (image.h * slide.w) - 1) * 50_000);
  const down = Math.round(((slide.w * image.h) / (image.w * slide.h) - 1) * 50_000);
  return across > 0 ? ` l="-${across}" r="-${across}"` : down > 0 ? ` t="-${down}" b="-${down}"` : "";
}

const pictureXml = ({ a, r }: Prefixes, rel: string, rect: string): string =>
  `<${a}:blipFill dpi="0" rotWithShape="1"><${a}:blip ${r}:embed="${rel}"/><${a}:srcRect/><${a}:stretch><${a}:fillRect${rect}/></${a}:stretch></${a}:blipFill>`;

export function setBackground(chain: SlideChain, op: Op, index: number, id: OpId): RefusalReason | null {
  const at = slideAt(chain.bound(), op.slide, null);
  if (!at.ok) return at.reason;
  const { part } = at.value.slide;
  const plan = chain.plan();
  const t = plan.tokens(part);
  const [x, cSld] = [picturePrefixes(t), kid(t, t.root, "cSld", P)];
  const tree = cSld === undefined ? undefined : kid(t, cSld, "spTree", P);
  if (x === null || cSld === undefined || tree === undefined) return fault(`the slide of ${part}`);
  const old = kid(t, cSld, "bg", P);
  if (op.ground === null && old === undefined) return { code: "no_change", index, why: "already_formatted" };
  let fill: string | null = "";
  if (op.ground !== null && "color" in op.ground) {
    fill = colourXml(`${x.a}:`, op.ground.color);
    if (fill === null) return invalid(`ops[${index}].ground.color`, `"${op.ground.color}" is no colour`, "six hex digits, or a theme colour such as accent1");
  } else if (op.ground !== null) {
    const picture = pictureOf(chain, plan, op.ground);
    if ("code" in picture) return picture;
    const { cx, cy } = chain.state.deck.size;
    fill = pictureXml(x, plan.relate(part, relType("image"), { part: picture.part }), past({ w: cx, h: cy }, picture.px));
  }
  const text = fill === "" ? "" : `<${x.p}:bg><${x.p}:bgPr>${fill}<${x.a}:effectLst/></${x.p}:bgPr></${x.p}:bg>`;
  const from = elementRange(t, tree).from;
  const splice = { ...(old === undefined ? { from, to: from } : elementRange(t, old)), text };
  plan.splice(part, splice);
  dropUnnamed(plan, part, [splice]);
  const s = chain.step(plan);
  if (!s.ok) return s.reason;
  chain.name({ op: id, anchor: op.slide, kind: "slide", box: null });
  const inked = inkPlaces(chain, op.slide, id, op.ground === null);
  if ("code" in inked) return inked;
  chain.said.push(...inked);
  return null;
}
