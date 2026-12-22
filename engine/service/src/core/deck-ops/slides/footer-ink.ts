// The colour a footer or number place takes on a layout that gains it from its master: the master's own where it reads
// on what the layout draws behind the place, else the text or the background colour of the layout's colour map,
// whichever reads there, as a divider on a dark field needs. A picture or a gradient behind the place says nothing.
import { contrast } from "../../checks/sheet-look.ts";
import {
  drawColor,
  type ColorContext,
  type LayoutModel,
  type MasterModel,
  type PieceModel,
  type PlaceholderModel,
} from "../../pml/index.ts";
import { A, attr, kid, P } from "../../pml/xml.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";

/** WCAG 2's least contrast for text under 18 pt. */
export const LEAST = 4.5;

/** The slot of a part's own background colour, a hex as it is; null for none, or for a picture or a gradient. */
function groundOf(t: XmlTokens, c: ColorContext): string | null {
  const cSld = kid(t, t.root, "cSld", P);
  const bg = cSld === undefined ? undefined : kid(t, cSld, "bg", P);
  if (bg === undefined) return null;
  const pr = kid(t, bg, "bgPr", P);
  const own = pr === undefined ? kid(t, bg, "bgRef", P) : kid(t, pr, "solidFill", A);
  const slot = own === undefined ? undefined : kid(t, own, "schemeClr", A);
  const hex = own === undefined ? undefined : kid(t, own, "srgbClr", A);
  const [ref, rgb] = [slot, hex].map((el) => (el === undefined ? null : (attr(t, el, "val") ?? null)));
  if (rgb != null) return rgb;
  return ref == null ? null : drawColor({ slot: ref as "tx1", mods: [] }, c).rgb;
}

/** The front one of `shapes` that covers the place's middle. */
function coverOf(shapes: readonly PieceModel[], box: NonNullable<PlaceholderModel["box"]>): PieceModel | undefined {
  const [x, y] = [box.x + box.w / 2, box.y + box.h / 2];
  return shapes.findLast(
    (s) =>
      s.fill !== "none" &&
      x >= s.box.x &&
      x <= s.box.x + s.box.w &&
      y >= s.box.y &&
      y <= s.box.y + s.box.h,
  );
}

/** What the layout, then the master, draws behind `box`, as RRGGBB; null where it is no one colour. */
export function behind(
  box: NonNullable<PlaceholderModel["box"]>,
  from: readonly { readonly shapes: readonly PieceModel[]; readonly t: XmlTokens }[],
  c: ColorContext,
): string | null {
  for (const { shapes, t } of from) {
    const fill = coverOf(shapes, box)?.fill;
    if (fill !== undefined) return typeof fill === "object" ? drawColor(fill, c).rgb : null;
    const ground = groundOf(t, c);
    if (ground !== null) return ground;
    if (/<p:bg>/u.test(t.source)) return null;
  }
  return "FFFFFF";
}

/** The slot the place's text takes on `layout` in place of `ph`'s, the master's; null where the master's reads there. */
export function placeInk(
  master: MasterModel,
  layout: LayoutModel,
  ph: PlaceholderModel,
  tokens: { readonly master: XmlTokens; readonly layout: XmlTokens },
): "tx1" | "bg1" | null {
  const c: ColorContext = { theme: master.theme.colors, map: layout.clrMapOvr ?? master.clrMap };
  const box = ph.box;
  if (box === null) return null;
  const under = behind(
    box,
    [
      { shapes: layout.shapes, t: tokens.layout },
      { shapes: layout.showMasterShapes ? master.shapes : [], t: tokens.master },
    ],
    c,
  );
  if (under === null) return null;
  const rgb = (slot: "tx1" | "bg1"): string => drawColor({ slot, mods: [] }, c).rgb;
  const color = ph.lstStyle?.get(1)?.defRun?.color;
  const own = color === undefined ? rgb("tx1") : drawColor(color, c).rgb;
  // A grey the master draws on its own ground stays there, however light it is.
  const home = behind(box, [{ shapes: master.shapes, t: tokens.master }], c);
  if (home === under || contrast(own, under) >= LEAST) return null;
  return contrast(rgb("bg1"), under) > contrast(rgb("tx1"), under) ? "bg1" : "tx1";
}
