// The words a new connector comes with, "Yes" by an arrow out of a decision: a text box beside it. Where another
// connector of the slide has words of its own the new ones are a copy of those and stand by it alike; else they take
// the size of the words in the piece the connector leaves, and stand near its start where they cover nothing
// (core/connect beside.ts); where every place covers something they have the fill of what is behind them.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu, OpId } from "@agentic-office/types";
import {
  besideAt,
  crosses,
  labelStep,
  seenBox,
  shownOn,
  wordsBeside,
  type Ground,
  type Joined,
  type Point,
  type Rect,
  type Stood,
} from "../../connect/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { withAttr, newEl, RPR_ATTRS } from "../../deck-write/el.ts";
import { PartLinks, linkedNew } from "../../deck-write/links.ts";
import { written } from "../../deck-write/marks.ts";
import { lookNear } from "../../deck-write/near-look.ts";
import { newParagraph } from "../../deck-write/newpara.ts";
import { writePara, type Para } from "../../deck-write/para.ts";
import { backgroundOf, drawnRgb, rgbOf } from "../../deck-write/shapes/paint.ts";
import { SINGLE_LINE_EM } from "../../fit/index.ts";
import { markupOf } from "../../deck-write/markup.ts";
import { effectiveRun, type EffectiveRun, type PieceModel, type SlideModel, type Xfrm } from "../../pml/index.ts";
import { A, P } from "../../pml/xml.ts";
import { forward, placedAt, type Placed } from "./frame.ts";
import type { Place } from "./places.ts";
import { addCopy, type NewText } from "./row-copy.ts";
import { paintXml, type Paint } from "./sets.ts";
import { anchorAt, type PieceUnit } from "./targets.ts";
import type { LookWork } from "./work.ts";

export interface Words {
  readonly w: LookWork;
  readonly slide: SlideModel;
  readonly id: OpId;
  readonly text: string;
  /** Where a problem with the words is named. */
  readonly field: string;
  readonly index: number;
  /** The connector's points on the slide, the piece it leaves and the one it comes to. */
  readonly path: readonly Point[];
  readonly from: Place;
  readonly to: Stood;
  readonly all: readonly Place[];
  readonly others: readonly Joined[];
  /** What the words are written after, and the transforms of the groups that hold it. */
  readonly after: { readonly piece: PieceModel; readonly anchor: AnchorId };
  readonly parent: readonly number[];
  readonly groups: readonly Xfrm[];
}

const INCH = 914_400;
/** PowerPoint's own insets of a text box's words, at the sides and above and below. */
const [SIDE, TOP] = [0.1 * INCH, 0.05 * INCH];
/** The most points words beside a connector stand at: they are read after what it joins. */
const MOST_PT = 14;

/** The lines of words with their breaks. */
const linesOf = (text: string): string[] => text.split("↵").map((l) => l.trim());

/** The width of the widest of the words' lines, by the face's own advances. */
function wide(x: Words, face: string, pt: number, bold: boolean, text: string): number {
  const { metrics } = x.w.ctx.fonts.face(face, bold, false, null);
  const half = metrics.unitsPerEm / 2;
  const units = (l: string): number => [...l].reduce((n, c) => n + (metrics.advance(c.codePointAt(0) ?? 0x20) ?? half), 0);
  return (Math.max(...linesOf(text).map(units)) / metrics.unitsPerEm) * pt * 12_700;
}

/** What is on the slide round the connector: a lane or a panel behind other pieces is no piece in the words' way. */
function groundOf(x: Words, grounded: boolean): { readonly ground: Ground; readonly lanes: readonly Place[] } {
  const { cx, cy } = x.w.state.deck.size;
  const { boxes, behind } = shownOn(x.all.map((p) => p.now));
  const joined = new Set(x.others.flatMap((j) => [j.start?.on, j.end?.on]));
  const isLane = (s: Stood): boolean => behind.has(s) && s !== x.from.now && !joined.has(s);
  const ground = {
    path: x.path,
    ends: [x.from.now, x.to].map((s) => seenBox(s.xfrm, s.groups)),
    slide: { l: 0, t: 0, r: cx, b: cy },
    pieces: [...boxes].flatMap(([s, b]) => (isLane(s) ? [] : [b])),
    lanes: [...boxes].flatMap(([s, b]) => (isLane(s) ? [b] : [])),
    lines: x.others.map((j) => j.path),
    grounded,
  };
  return { ground, lanes: x.all.filter((p) => boxes.has(p.now) && isLane(p.now)) };
}

/** The colour behind a place: of the smallest lane its middle lies in, else of the slide's background; null for no one colour. */
function behindOf(x: Words, lanes: readonly Place[], { l, t, r, b }: Rect): string | null {
  const [mx, my] = [(l + r) / 2, (t + b) / 2];
  const area = (c: Rect): number => (c.r - c.l) * (c.b - c.t);
  const [lane] = lanes
    .flatMap(({ now, piece: { fill } }) => (typeof fill === "string" ? [] : [{ box: seenBox(now.xfrm, now.groups), fill }]))
    .filter(({ box }) => box.l <= mx && mx <= box.r && box.t <= my && my <= box.b)
    .sort((p, q) => area(p.box) - area(q.box));
  return lane === undefined ? backgroundOf(x.w.d, x.slide) : drawnRgb(x.w.d, x.slide, lane.fill);
}

function groundIn(x: Words, rgb: string | null): Paint {
  return rgb === null || rgb === rgbOf(x.w.d, x.slide, { ref: "bg1" }) ? { ref: "bg1" } : { rgb };
}

/** Words beside another connector of the same parent, which the new ones are a copy of, and that connector. */
function likeOf(x: Words): { readonly place: Place; readonly by: Joined; readonly anchor: AnchorId } | null {
  const beside = wordsBeside(x.all.map((p) => p.now), x.others);
  for (const [label, by] of beside) {
    const place = x.all.find((p) => p.now === label);
    const anchor = place === undefined ? null : anchorAt(x.w, x.slide, place.path);
    if (place !== undefined && anchor !== null && `${place.path.slice(0, -1)}` === `${x.parent}`) return { place, by, anchor };
  }
  return null;
}

/** The box a spot is as a piece's own in the connector's parent. */
function placedIn(x: Words, s: Rect): Placed {
  const own = { x: 0 as Emu, y: 0 as Emu, cx: Math.round(s.r - s.l) as Emu, cy: Math.round(s.b - s.t) as Emu, rot: 0 };
  const p: Placed = { own, groups: x.groups };
  return { ...p, own: placedAt(p, Math.round(s.l), Math.round(s.t)) };
}

const textOf = (r: { readonly kind: string; readonly text?: string }): string => (r.kind === "break" ? "↵" : (r.text ?? ""));
/** How much wider than its words a text box made to them is at most, and how much of it other words may leave empty. */
const [LOOSE, SPARE] = [0.1 * INCH, 0.25 * INCH];

/** The size of a copy of `place` that holds `text`: as wide as it, but as wide as those words where they need more, or far less than its own did. */
function sizeFor(x: Words, place: Place, b: Rect, text: string): { readonly w: number; readonly h: number } {
  const run = effectiveRun(x.w.state.deck, x.slide, { piece: [...place.path] }, 0, 0);
  const was = (place.piece.text?.paragraphs[0]?.runs ?? []).map(textOf).join("");
  const needs = (t: string): number => wide(x, run.face, run.sizePt, run.bold, t) + 2 * SIDE;
  const [now, need] = [b.r - b.l, needs(text)];
  const least = now - needs(was) <= LOOSE && now - need > SPARE ? 0 : now;
  const more = (linesOf(text).length - linesOf(was).length) * run.sizePt * 12_700 * SINGLE_LINE_EM;
  return { w: Math.max(least, need), h: b.b - b.t + more };
}

function copied(x: Words, words: NewText, like: NonNullable<ReturnType<typeof likeOf>>): RefusalReason | null {
  const { w, slide } = x;
  const { place, by, anchor } = like;
  const b = seenBox(place.now.xfrm, place.now.groups);
  const size = sizeFor(x, place, b, words.text);
  const [dx, dy] = labelStep(b, by.path, x.path);
  // The new words stand off the run as the others do, a longer one's nearer edge where theirs is.
  const [l, top] = [b.l + dx - (size.w - (b.r - b.l)) / 2, b.t + dy];
  const as = { l, t: top, r: l + size.w, b: top + size.h };
  const { fill: had } = place.piece;
  const { ground, lanes } = groundOf(x, typeof had !== "string" && crosses(by.path, b));
  const { at, covers } = besideAt(ground, size, as) ?? { at: as, covers: false };
  // A fill in the colour behind the words was there for what they cover; one of another colour is their look.
  const same = typeof had !== "string" && drawnRgb(w.d, slide, had) === behindOf(x, lanes, b);
  const plain = same || had === "none" || had === "inherited";
  const kept = !plain || (ground.grounded && at === as);
  const fill = kept ? undefined : covers ? groundIn(x, behindOf(x, lanes, at)) : same ? ("none" as const) : undefined;
  const u: PieceUnit = {
    kind: place.path.length > 1 ? "member" : "piece",
    anchor,
    slide,
    index: w.slideNumber(slide) - 1,
    path: place.path,
    piece: place.piece,
  } as PieceUnit;
  const placed = placedIn(x, at);
  const item = { u, box0: place.piece.box, placed, resized: false, centred: null };
  addCopy(w, { of: item, text: [words], placed, ...(fill === undefined ? {} : { fill }) }, x.id, x.after);
  return null;
}

/** The look of the words in the piece the connector leaves; null where it holds none. */
function runIn(x: Words): EffectiveRun | null {
  const { piece, path } = x.from;
  const k = piece.text?.paragraphs.findIndex((p) => p.runs.length > 0) ?? -1;
  return k < 0 ? null : effectiveRun(x.w.state.deck, x.slide, { piece: [...path] }, k, 0);
}

const sizedAt = (p: Para, pt: number): Para => ({
  ...p,
  items: p.items.map((i) =>
    i.kind === "run"
      ? { ...i, rPr: withAttr(i.rPr ?? newEl(`${p.pfx}rPr`), "sz", String(Math.round(pt * 100)), RPR_ATTRS), raw: null }
      : i,
  ),
});

function made(x: Words, words: NewText): RefusalReason | null {
  const { w, slide, id } = x;
  const t = w.d.plan.tokens(slide.part);
  const [a, p] = [`${prefixFor(t, A) ?? "a"}:`, `${prefixFor(t, P) ?? "p"}:`];
  const run = runIn(x);
  const pt = Math.min(run?.sizePt ?? 12, MOST_PT);
  // Regular, unless the line's own marks say otherwise: a bold note of their size elsewhere on the slide says nothing of them.
  const beside = lookNear(w.d, slide, pt);
  const { bold: _b, italic: _i, ...look } = beside.look;
  const near = { ...beside, look };
  const face = look.face?.name ?? run?.face ?? "";
  const width = wide(x, face, pt, false, words.text) + 2 * SIDE;
  const height = linesOf(words.text).length * pt * 12_700 * SINGLE_LINE_EM + 2 * TOP;
  const { ground, lanes } = groundOf(x, false);
  const spot = besideAt(ground, { w: width, h: height });
  if (spot === null) return null;
  const placed = placedIn(x, spot.at);
  const { own } = placed;
  const like = newParagraph(w.d, a, words.text, words.marks, 1, { kind: "near", near });
  const para = sizedAt(linkedNew(() => new PartLinks(w.d, slide.part), like, words.links), pt);
  const n = w.d.shapeIds.next(slide.part, t);
  // A box that is as wide as its words, as PowerPoint makes one that is clicked and typed into.
  const xml =
    `<${p}sp><${p}nvSpPr><${p}cNvPr id="${n}" name="TextBox ${n - 1}"/><${p}cNvSpPr txBox="1"/><${p}nvPr/></${p}nvSpPr>` +
    `<${p}spPr><${a}xfrm><${a}off x="${own.x}" y="${own.y}"/><${a}ext cx="${own.cx}" cy="${own.cy}"/></${a}xfrm>` +
    `<${a}prstGeom prst="rect"><${a}avLst/></${a}prstGeom>${spot.covers ? paintXml(a, groundIn(x, behindOf(x, lanes, spot.at))) : `<${a}noFill/>`}</${p}spPr>` +
    `<${p}txBody><${a}bodyPr wrap="none" rtlCol="0"><${a}spAutoFit/></${a}bodyPr><${a}lstStyle/>${writePara(para)}</${p}txBody></${p}sp>`;
  const kind = x.parent.length === 0 ? "piece" : "member";
  const anchor = w.d.mint(id);
  const box: Box = forward(placed);
  w.added.push({ op: id, slide, after: x.after.piece, xml, anchor, kind, to: { after: x.after.anchor } });
  w.d.facts.made.push({ op: id, anchor, kind, slide: w.slideNumber(slide), label: "text box", from: null });
  w.d.declare({ op: id, anchor, kind, text: words.text, box });
  w.facts.pieces.push({ op: id, anchor, before: null, after: box, what: `"${words.text}" beside it` });
  w.changed(slide, anchor);
  return null;
}

/** Writes the words beside a new connector; the refusal their markup earns. */
export function writeWords(x: Words): RefusalReason | null {
  const markup = markupOf(x.w.d.ctx, x.text, x.index, x.field, true);
  if (markup !== null) return markup;
  const nw = written(x.w.d, x.text, x.field, null);
  if (!nw.ok) return nw.reason;
  const words: NewText = { ...nw.value, links: nw.value.links ?? [] };
  const like = likeOf(x);
  return like === null ? made(x, words) : copied(x, words, like);
}
