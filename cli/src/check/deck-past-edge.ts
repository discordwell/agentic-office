// Words that run past the slide's edge, where a viewer sees them cut or not at all: the place that brings their box back
// inside the slide's own margin with nothing in the way, or the size that keeps them in their box; and a box that is
// nowhere on the slide, which no smaller text brings back, called so.
import type { Box, Emu } from "@agentic-office/types";
import { union } from "@agentic-office/service/core/fit";
import { effectiveBody, type TextBody } from "@agentic-office/service/core/pml";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import type { StillFault } from "@agentic-office/service/ao/found";
import { landsClear, roomFor } from "@agentic-office/deck/found/deck-lands";
import { shareWay, sizeWay } from "@agentic-office/deck/found/deck-size-ways";
import { wrappedIn } from "@agentic-office/deck/found/deck-wrapped";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

const PAST = /^its words run [\d.]+ in past the slide's (left|top|right|bottom) edge$/u;
const EMU = 914_400;
/** The margin of a slide whose title tells none, and the least and the most of one that a title tells. */
const MARGIN = 0.5;
const [LEAST, MOST] = [0.3, 1.5];
/** A box narrower than this, in inches, breaks its words apart. */
const NARROWEST = 1.5;

const inch = (emu: number): string => (emu / EMU).toFixed(2);
const WHERE: Readonly<Record<string, string>> = { left: "left of it", right: "right of it", top: "above it", bottom: "below it" };

/** How far the slide's title stands from its left and its right edge, as all else on it does. */
function marginOf(s: Slide, side: string, cx: number): number {
  const title = s.fit.all.find(([p]) => p.placeholder?.type === "title")?.[2]?.box;
  const from = title === undefined || side === "top" || side === "bottom" ? MARGIN : (side === "left" ? title.x : cx - title.x - title.w) / EMU;
  return (from >= LEAST && from <= MOST ? from : MARGIN) * EMU;
}

/** Whether a box has nothing on a slide of this size. */
const isOff = (b: Box, { cx, cy }: { readonly cx: number; readonly cy: number }): boolean => b.x >= cx || b.y >= cy || b.x + b.w <= 0 || b.y + b.h <= 0;

interface Own {
  readonly anchor: string;
  readonly path: readonly number[];
  readonly text: TextBody;
  /** Its box as the file states it, and as it is drawn: one that grows with its words is as high as they are. */
  readonly stated: Box;
  readonly box: Box;
  /** The box with the words that run out of it. */
  readonly reach: Box;
  /** Whether its words are set not to wrap. */
  readonly loose: boolean;
}

/** The place inside the margin for a box that reaches past `side`; null where it has no room or meets a piece there. */
function placed(d: DrawnDeck, s: Slide, { anchor, stated, reach }: Own, side: string): string | null {
  const { cx, cy } = d.deck.size;
  const across = side === "left" || side === "right";
  const [edge, was, from, long, whole] = across ? (["left edge", stated.x, reach.x, reach.w, cx] as const) : (["top", stated.y, reach.y, reach.h, cy] as const);
  const [margin, first] = [marginOf(s, side, cx), side === "left" || side === "top"];
  if (long > whole - 2 * margin) return null;
  const by = first ? margin - from : whole - margin - long - from;
  if (first ? by <= 0 : by >= 0) return null;
  return landsClear(d, s, anchor, across ? { x: by, y: 0 } : { x: 0, y: by }) ? `set its ${edge} at ${inch(was + by)} in, not ${inch(was)} in` : null;
}

/** What has words set not to wrap break into lines, without which no width holds them. */
const WRAP = "let its words wrap (python-pptx: text_frame.word_wrap = True), and ";

/** The width in which a box that reaches past the right edge ends at the margin, and the height its words take there; null where it has not the room. */
function narrowed(d: DrawnDeck, s: Slide, { path, text, stated, box, reach, loose }: Own): string | null {
  const from = loose ? stated : box;
  const w = d.deck.size.cx - marginOf(s, "right", d.deck.size.cx) - from.x;
  if (w < NARROWEST * EMU || (!loose && reach.w > box.w + 1)) return null;
  const to = { ...from, w: w as Emu };
  const laid = wrappedIn(d.deck, s.fit.slide, path, text, to);
  const h = laid.needs <= stated.h ? stated.h : Math.ceil((laid.needs / EMU) * 20 + 0.5) * (EMU / 20);
  if (laid.status === "not_computed" || !roomFor(d.deck.size, s.fit, path)(box, { ...to, h: h as Emu })) return null;
  return `${loose ? WRAP : ""}set its width at ${inch(w)} in, not ${inch(stated.w)} in${h === stated.h ? "" : `, and its height at ${inch(h)} in, not ${inch(stated.h)} in`}`;
}

/** What PowerPoint keeps free at the sides of words, both together. */
const SIDES = 0.2 * EMU;

/** The size at which the words stay in their box, or on their one line up to the slide's margin, and so on the slide; null for others past a side of it. */
function smaller(d: DrawnDeck, s: Slide, { path, text, stated, box, reach, loose }: Own, side: string, role: string | null): string | null {
  const { cx } = d.deck.size;
  const upright = side === "top" || side === "bottom";
  const share = (cx - marginOf(s, "right", cx) - stated.x - SIDES) / (reach.w - SIDES);
  const size = upright ? sizeWay(d, s, { path, text, box, role }) : side === "right" && loose && share < 1 && reach.x >= stated.x - 1 ? shareWay(d, s, { path, text }, share) : null;
  return size === null ? null : `${size}, to keep its words on the slide`;
}

/** A fault of words past the slide's edge, with what brings them back in place of "move or narrow". */
export function pastEdge(d: DrawnDeck, s: Slide | null, f: StillFault): StillFault {
  const side = PAST.exec(f.seen)?.[1];
  const anchor = f.key.split(">")[0] ?? "";
  const path = s?.at.get(anchor);
  const [p, , extent] = s?.fit.all.find(([, at]) => at === path) ?? [];
  if (s === null || side === undefined || path?.length !== 1 || p === undefined || p.text === null || extent === undefined || extent.turned) return f;
  const { box } = extent;
  if (isOff(box, d.deck.size))
    return { ...f, seen: `it stands wholly off the slide, ${WHERE[side] ?? ""}: no viewer sees its words, and whoever opens the file does`, fix: "take it out, or move it onto the slide if it is to be seen" };
  const own = { anchor, path, text: p.text, stated: p.box, box, reach: union([box, ...(extent.text === null ? [] : [extent.text])]) ?? box, loose: effectiveBody(d.deck, s.fit.slide, p).wrap === "none" };
  const fix = placed(d, s, own, side) ?? (side === "right" ? narrowed(d, s, own) : null) ?? smaller(d, s, own, side, p.placeholder?.type ?? null);
  return fix === null ? f : { ...f, fix };
}
