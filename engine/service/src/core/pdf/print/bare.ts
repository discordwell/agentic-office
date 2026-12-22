// A line on a page with no print of its own: where the file's other pages set such a line, from the page's top and
// under the line before it.
import type { Rect } from "@agentic-office/types";
import { displaySize, type PageModel, type PdfModel } from "../read/index.ts";
import type { House, Role } from "./house.ts";
import type { NewLine } from "./lines.ts";
import { baseAt, textArea, type Spot } from "./place.ts";

/** What a letter reaches over its baseline, in sizes. */
const OVER = 0.88;
const ITEM = /^(?:[•‣▪◦–-]|\d{1,3}[.)]|[a-z][.)])\s/u;

/** `first`: the page has no line over it. */
export function roleOf(l: NewLine, first: boolean): Role {
  if (l.heading > 0) return first && l.heading === 1 ? "open" : "part";
  if (l.number !== null) return "entry";
  return ITEM.test(l.text) ? "item" : "text";
}

/** The text's sides on the file's other pages, and its top and foot. */
export function bareArea(model: PdfModel, page: PageModel, house: House, size: number): Rect {
  const area = textArea(model, page);
  const [text, right] = [house.stand("text"), house.right()];
  const x0 = text?.side === "left" ? text.x : area.x0;
  // Lines broken well short of the paper's other side end at a margin of their own.
  const x1 = right !== null && right < area.x1 - 4 * size ? right : area.x1;
  return { ...area, x0, x1: Math.max(x1, x0 + 10 * size) };
}

/** How far a line stands under the one before it where the file shows no such pair, more over a heading. */
export const plainStep = (over: number, size: number, role: Role): number =>
  1.25 * Math.max(size, over) + (role === "part" ? 0.9 : 0.45) * size;

/** The place of a line that says no side of its own. */
export function bareSpot(
  l: NewLine,
  of: { readonly role: Role; readonly size: number; readonly page: PageModel; readonly house: House; readonly area: Rect },
  before: { readonly base: number; readonly size: number; readonly role: Role } | null,
): Spot {
  const { role, size, house, area } = of;
  const { h } = displaySize(of.page);
  const stand = l.number === null ? (house.stand(role) ?? house.stand("text")) : null;
  const own = l.said.down !== null ? baseAt(l.said.down, h, size) : null;
  const under = before === null ? null : before.base + (house.step(before.role, role) ?? plainStep(before.size, size, role));
  const opening = house.base("open");
  // Text that opens a page where the others open with a heading starts as high as that does.
  const top = house.base(role) ?? (opening === null ? null : opening - OVER * ((house.look("open")?.size ?? size) - size));
  const base = own ?? under ?? top ?? area.top + OVER * size;
  if (stand?.side === "centre") return { side: "centre", x: stand.x, room: 2 * Math.min(stand.x - area.x0, area.x1 - stand.x), base };
  const x = stand === null || stand.x > area.x1 - 10 * size ? area.x0 : stand.x;
  return { side: "left", x, room: area.x1 - x, base };
}
