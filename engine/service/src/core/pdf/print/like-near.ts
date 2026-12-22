// The look a new line has: that of the lines near it of its kind, and over it what it says of itself.
import type { ObjectDoc } from "../objects/index.ts";
import type { PdfModel } from "../read/index.ts";
import type { Page } from "../words/page.ts";
import type { House, Role } from "./house.ts";
import { blockAt, type NewLine, type Said } from "./lines.ts";
import { nearestLook, type Look } from "./look.ts";

const PLAIN: Look = {
  size: 11,
  colour: "#000000",
  style: { bold: false, italic: false, serif: false, fixed: false },
  fonts: { wide: null, plain: null },
  leading: 1.25,
};

const looksAlike = (a: Look, b: Look | null): boolean => a.size === b?.size && a.colour === b.colour;

/** The look a line starts from: its kind's nearest, a heading's over a file without one a half larger and bold. */
export function likeOf(doc: ObjectDoc, model: PdfModel, p: Page, l: NewLine, role: Role, house: House): Look {
  const { page } = p;
  const from = (blockAt(p, l.under) ?? -1) + 1;
  const text = nearestLook(doc, model, page, from, "text");
  if (l.heading === 0) return text ?? nearestLook(doc, model, page, from, "heading") ?? PLAIN;
  const heading = nearestLook(doc, model, page, from, "heading");
  // The heading that opens a page is no pattern for one lower down on it, where the file has a kind for those.
  if (heading !== null) return role === "part" && looksAlike(heading, house.look("open")) ? (house.look("part") ?? heading) : heading;
  const base = text ?? PLAIN;
  return { ...base, size: Math.round(base.size * 1.5), style: { ...base.style, bold: true }, fonts: { wide: null, plain: null } };
}

/** The look a line has: what it says over what it is like; a style of its own takes no font of the other's. */
export function lookNow(like: Look, s: Said): Look {
  const [bold, italic] = [s.bold ?? like.style.bold, s.italic ?? like.style.italic];
  const own = bold === like.style.bold && italic === like.style.italic;
  return {
    ...like,
    size: s.size ?? like.size,
    colour: s.colour ?? like.colour,
    style: { ...like.style, bold, italic },
    fonts: own ? like.fonts : { wide: null, plain: null },
  };
}
