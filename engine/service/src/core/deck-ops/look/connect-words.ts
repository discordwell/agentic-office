// The words a new connector comes with, "Yes" by an arrow out of a decision: a text box beside it. Where another
// connector of the slide has words of its own the new ones are a copy of those and stand by it alike; else they take
// the size of the words in the piece the connector leaves, and stand near its start, above a run that goes across and
// right of one that goes down, on the side and at the run where they cover nothing.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu, OpId } from "@agentic-office/types";
import {
  labelStep,
  seenBox,
  wordsBeside,
  type Joined,
  type Point,
  type Rect,
} from "../../connect/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { withAttr, newEl, RPR_ATTRS } from "../../deck-write/el.ts";
import { PartLinks, linkedNew } from "../../deck-write/links.ts";
import { written } from "../../deck-write/marks.ts";
import { lookNear } from "../../deck-write/near-look.ts";
import { newParagraph } from "../../deck-write/newpara.ts";
import { writePara, type Para } from "../../deck-write/para.ts";
import { SINGLE_LINE_EM } from "../../fit/index.ts";
import { markupIn } from "../../ops/text.ts";
import { effectiveRun, type EffectiveRun, type PieceModel, type SlideModel, type Xfrm } from "../../pml/index.ts";
import { A, P } from "../../pml/xml.ts";
import { forward, placedAt, type Placed } from "./frame.ts";
import type { Place } from "./places.ts";
import { addCopy, type NewText } from "./row-copy.ts";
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
  /** The connector's points on the slide, and the piece it leaves. */
  readonly path: readonly Point[];
  readonly from: Place;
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

/** The width of a line of words, by the face's own advances. */
function wide(x: Words, face: string, pt: number, bold: boolean, text: string): number {
  const { metrics } = x.w.ctx.fonts.face(face, bold, false, null);
  const half = metrics.unitsPerEm / 2;
  const units = [...text].reduce((n, c) => n + (metrics.advance(c.codePointAt(0) ?? 0x20) ?? half), 0);
  return (units / metrics.unitsPerEm) * pt * 12_700;
}

const over = (a: Rect, b: Rect): boolean => a.l < b.r && b.l < a.r && a.t < b.b && b.t < a.b;
const rectOf = (x: number, y: number, w: number, h: number): Rect => ({ l: x, t: y, r: x + w, b: y + h });

/** Where words of a size can stand by a path, the best first: at its first run near the start, then further along. */
function spots(path: readonly Point[], w: number, h: number): Rect[] {
  return path.slice(1).flatMap(([x2, y2], i) => {
    const [x1, y1] = path[i] ?? [x2, y2];
    const [dx, dy] = [x2 - x1, y2 - y1];
    if (Math.abs(dx) >= Math.abs(dy)) {
      const x = x1 + Math.sign(dx) * Math.min(Math.abs(dx) / 2, w / 2 + SIDE / 2);
      const y = dx === 0 ? y1 : y1 + (dy * (x - x1)) / dx;
      return [rectOf(x - w / 2, y - h, w, h), rectOf(x - w / 2, y, w, h)];
    }
    const y = y1 + Math.sign(dy) * Math.min(Math.abs(dy) / 2, h / 2 + TOP);
    const x = x1 + (dx * (y - y1)) / dy;
    return [rectOf(x, y - h / 2, w, h), rectOf(x - w, y - h / 2, w, h)];
  });
}

/** The first of the spots that covers no other piece's words or shape, else the first of all. */
function clear(x: Words, at: readonly Rect[]): Rect | undefined {
  const taken = x.all.flatMap(({ now, piece }) => {
    const b = seenBox(now.xfrm, now.groups);
    const behind = [x.path[0], x.path.at(-1)].every((p) => p !== undefined && p[0] > b.l && p[0] < b.r && p[1] > b.t && p[1] < b.b);
    return piece.kind === "connector" || piece.kind === "group" || piece.hidden || behind ? [] : [b];
  });
  return at.find((s) => !taken.some((b) => over(s, b))) ?? at[0];
}

/** Words beside another connector of the same parent, which the new ones are a copy of, and that connector. */
function likeOf(x: Words): { readonly place: Place; readonly by: Joined } | null {
  const beside = wordsBeside(x.all.map((p) => p.now), x.others);
  for (const [label, by] of beside) {
    const place = x.all.find((p) => p.now === label);
    if (place !== undefined && `${place.path.slice(0, -1)}` === `${x.parent}`) return { place, by };
  }
  return null;
}

/** The box a spot is as a piece's own in the connector's parent. */
function placedIn(x: Words, s: Rect): Placed {
  const own = { x: 0 as Emu, y: 0 as Emu, cx: Math.round(s.r - s.l) as Emu, cy: Math.round(s.b - s.t) as Emu, rot: 0 };
  const p: Placed = { own, groups: x.groups };
  return { ...p, own: placedAt(p, Math.round(s.l), Math.round(s.t)) };
}

function copied(x: Words, words: NewText, like: NonNullable<ReturnType<typeof likeOf>>): RefusalReason | null {
  const { w, slide } = x;
  const { place, by } = like;
  const anchor = anchorAt(w, slide, place.path);
  if (anchor === null) return null;
  const b = seenBox(place.now.xfrm, place.now.groups);
  const run = effectiveRun(w.state.deck, slide, { piece: [...place.path] }, 0, 0);
  const need = wide(x, run.face, run.sizePt, run.bold, words.text) + 2 * SIDE;
  const [width, h] = [Math.max(b.r - b.l, need), b.b - b.t];
  const [dx, dy] = labelStep(b, by.path, x.path);
  // The new words stand off the run as the others do, a longer one's nearer edge where theirs is.
  const as = rectOf(b.l + dx - (width - (b.r - b.l)) / 2, b.t + dy, width, h);
  const at = clear(x, [as, ...spots(x.path, width, h)]) ?? as;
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
  addCopy(w, { of: item, text: [words], placed }, x.id, x.after);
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
  const { look: { bold: _b, italic: _i, ...look }, color } = lookNear(w.d, slide, pt);
  const near = { look, color };
  const face = look.face?.name ?? run?.face ?? "";
  const width = wide(x, face, pt, false, words.text) + 2 * SIDE;
  const at = clear(x, spots(x.path, width, pt * 12_700 * SINGLE_LINE_EM + 2 * TOP));
  if (at === undefined) return null;
  const placed = placedIn(x, at);
  const { own } = placed;
  const like = newParagraph(w.d, a, words.text, words.marks, 1, { kind: "near", near });
  const para = sizedAt(linkedNew(() => new PartLinks(w.d, slide.part), like, words.links), pt);
  const n = w.d.shapeIds.next(slide.part, t);
  // A box that is as wide as its words, as PowerPoint makes one that is clicked and typed into.
  const xml =
    `<${p}sp><${p}nvSpPr><${p}cNvPr id="${n}" name="TextBox ${n - 1}"/><${p}cNvSpPr txBox="1"/><${p}nvPr/></${p}nvSpPr>` +
    `<${p}spPr><${a}xfrm><${a}off x="${own.x}" y="${own.y}"/><${a}ext cx="${own.cx}" cy="${own.cy}"/></${a}xfrm>` +
    `<${a}prstGeom prst="rect"><${a}avLst/></${a}prstGeom><${a}noFill/></${p}spPr>` +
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
  const markup = markupIn(x.text, x.index, x.field, true, "");
  if (markup !== null) return markup;
  const nw = written(x.w.d, x.text, x.field, null);
  if (!nw.ok) return nw.reason;
  const words: NewText = { ...nw.value, links: nw.value.links ?? [] };
  const like = likeOf(x);
  return like === null ? made(x, words) : copied(x, words, like);
}
