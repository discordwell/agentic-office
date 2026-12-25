// The pictures of a Word file drawn out of their own shape, a face made wide, and those wider than their page, as a
// script leaves them that gives a picture two sizes or none. A picture's own shape is its pixels', less what is cropped.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attr, child, partBytes, setupOf, viewOf, type Named } from "../../core/index.ts";
import { bodyChild, sectionFrom } from "../../core/ops/section.ts";
import { heldAs } from "../../core/pdf/pictures/jpeg.ts";
import { pixelSize } from "../../core/pml/image-size.ts";
import { mediaSign, partAt } from "./media.ts";
import { copied, over, spaced, tokensOf, wordsAt } from "./word-tokens.ts";

export interface OddPicture {
  /** The same picture in another reading of the file. */
  readonly sign: string;
  /** What a reader knows it by: its description, else the words before it; "" for neither. */
  readonly alt: string;
  readonly after: string;
  /** Its width and height on the page, in points. */
  readonly width: number;
  readonly height: number;
  /** How many times too wide it is for its height, under 1 for too narrow; null where its shape is its own or not known. */
  readonly pulled: number | null;
  /** The page's width and its text's, in points, where it runs off the page; null where it does not. */
  readonly page: { readonly width: number; readonly text: number } | null;
}

const EMU = 12700;
const TWIPS = 20;
/** Out of shape by less than this is not seen. */
const SEEN = 1.1;
/** A picture of fewer pixels one way is a rule or a dot, drawn to any size. */
const LINE = 40;
const WHOLE = 100000;
const QUARTER = 5400000;

const number = (n: Named, at: number, name: string): number => (at < 0 ? 0 : Number(attr(n, at, "", name) ?? 0));

/** Whether a photo may be kept on its side, with a note to turn it: a whole JPEG says so itself, any other picture may. */
function onItsSide(b: Uint8Array): boolean {
  if (b[0] !== 0xff || b[1] !== 0xd8) return true;
  try {
    return heldAs(b) >= 5;
  } catch {
    return true;
  }
}

/** How many times too wide `cx` by `cy` is for the picture at `pic`; null where that is not known. */
function pulledOf(n: Named, pic: number, bytes: Uint8Array, cx: number, cy: number): number | null {
  const size = pixelSize(bytes);
  if (size === null || size.w < LINE || size.h < LINE) return null;
  const fill = child(n, pic, "pic:blipFill");
  const frame = child(n, child(n, pic, "pic:spPr"), "a:xfrm");
  const own = child(n, frame, "a:ext");
  const crop = child(n, fill, "a:srcRect");
  // One turned on its side, tiled, or with two sizes that differ is drawn otherwise than its frame says.
  if (child(n, fill, "a:stretch") < 0 || number(n, frame, "rot") % (2 * QUARTER) !== 0) return null;
  if (own >= 0 && Math.abs((number(n, own, "cx") * cy) / (number(n, own, "cy") * cx) - 1) > 0.02) return null;
  const kept = (a: string, b: string): number => 1 - (number(n, crop, a) + number(n, crop, b)) / WHOLE;
  const natural = (size.w * kept("l", "r")) / (size.h * kept("t", "b"));
  const pulled = cx / cy / natural;
  // One on its side has its two sizes the other way round.
  const turned = (cx / cy) * (size.w / size.h);
  if (!Number.isFinite(pulled) || pulled <= 0 || (Math.abs(turned - 1) < 0.03 && onItsSide(bytes))) return null;
  return pulled > SEEN || pulled < 1 / SEEN ? pulled : null;
}

/** The words of the paragraph the picture is in, else of the nearest one before it. */
function wordsBefore(n: Named, at: number): string {
  const own = over(n, at, "w:p");
  return tokensOf(n, "w:p").filter((p) => p <= own).toReversed().map((p) => spaced(wordsAt(n, p))).find((w) => /\p{L}/u.test(w)) ?? "";
}

function pictureAt(doc: OpenDocument, part: PartName, n: Named, at: number, body: boolean): OddPicture | null {
  const holder = [child(n, at, "wp:inline"), child(n, at, "wp:anchor")].find((x) => x >= 0) ?? -1;
  const pics = tokensOf(n, "pic:pic", at);
  const [pic] = pics;
  if (holder < 0 || pic === undefined || pics.length > 1 || over(n, pic, "wpg:wgp") >= 0) return null;
  const extent = child(n, holder, "wp:extent");
  const [cx, cy] = [number(n, extent, "cx"), number(n, extent, "cy")];
  const media = partAt(doc, part, attr(n, child(n, child(n, pic, "pic:blipFill"), "a:blip"), "r", "embed") ?? null);
  const bytes = media === null ? undefined : partBytes(doc, media);
  if (cx <= 0 || cy <= 0 || bytes?.ok !== true) return null;
  const inline = n.name[holder] === "wp:inline";
  const sect = body && inline && over(n, at, "w:tbl") < 0 ? sectionFrom(n, bodyChild(n, at)) : -1;
  const setup = sect < 0 ? null : setupOf(n, sect);
  const width = cx / EMU;
  const off = setup !== null && width > (setup.width - setup.margins.left) / TWIPS + 1;
  const behind = /^(?:1|true)$/u.test(attr(n, holder, "", "behindDoc") ?? "");
  const pulled = behind ? null : pulledOf(n, pic, bytes.bytes, cx, cy);
  if (pulled === null && !off) return null;
  const props = child(n, holder, "wp:docPr");
  return {
    sign: mediaSign(doc, media),
    alt: spaced(attr(n, props, "", "descr") ?? ""),
    after: wordsBefore(n, at),
    width,
    height: cy / EMU,
    pulled,
    page: off ? { width: setup.width / TWIPS, text: (setup.width - setup.margins.left - setup.margins.right) / TWIPS } : null,
  };
}

/** The pictures of the text, its headers and footers that are out of shape or run off the page, in reading order. */
export function oddPictures(doc: OpenDocument): OddPicture[] {
  return viewOf(doc).wdoc.stories.flatMap((s) =>
    s.scope === "cmt" ? [] : tokensOf(s.named, "w:drawing").flatMap((at) => (copied(s.named, at) ? [] : (pictureAt(doc, s.part, s.named, at, s.scope === "body") ?? []))),
  );
}
