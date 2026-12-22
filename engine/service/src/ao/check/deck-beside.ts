// A box put on a slide that is unlike those it stands among: one that no arrow joins where arrows join all the others,
// one in a row of like boxes with other corners, no fill or no frame, one of a new slide drawn otherwise than the box
// with the same words in the same place of the deck's other slides, and one filled on a picture whose words had none.
import type { DeckModel, PieceModel, SlideModel } from "../../core/pml/index.ts";
import { every, pieceWords, slideName } from "./deck-things.ts";
import { cut, some, type Finding } from "./things.ts";

const INCH = 914_400;
/** How far an arrow's end stands from a box it leads to, at most, where the file does not say what it joins. */
const REACH = 0.15 * INCH;
/** How far out of line boxes of one row or column stand, at most, and how unlike their sizes are. */
const LINE = 0.08 * INCH;
const SIZE = 0.1;
/** Boxes alike from which another is told to be unlike them; slides that hold the same box. */
const ALIKE = 3;

type Frame = PieceModel["box"];
const near = (a: number, b: number, by: number): boolean => Math.abs(a - b) <= by;
const sized = (a: Frame, b: Frame): boolean => near(a.w, b.w, SIZE * Math.max(a.w, b.w)) && near(a.h, b.h, SIZE * Math.max(a.h, b.h));
const inRow = (a: Frame, b: Frame): boolean => (near(a.y, b.y, LINE) && near(a.h, b.h, LINE)) || (near(a.x, b.x, LINE) && near(a.w, b.w, LINE));

const isBox = (p: PieceModel): boolean => (p.kind === "shape" || p.kind === "text") && p.placeholder === null && !p.hidden && p.boxFrom === "slide" && p.connector === null && !isArrow(p);
const isArrow = (p: PieceModel): boolean => p.connector !== null || /arrow|chevron/iu.test(p.geometry ?? "");
const filled = (p: PieceModel): boolean => p.fill !== "none" && !(p.fill === "inherited" && (p.style?.fill ?? null) === null);

/** Boxes with words, and those among them the old slide does not hold. */
const boxesOn = (s: SlideModel): PieceModel[] => every(s.pieces).filter((p) => isBox(p) && pieceWords(p) !== "");
const isNew = (was: readonly PieceModel[]): ((p: PieceModel) => boolean) => {
  const words = new Set(was.map(pieceWords));
  return (p) => !words.has(pieceWords(p)) && !was.some((o) => o.fileId === p.fileId && sized(o.box, p.box) && near(o.box.x, p.box.x, LINE) && near(o.box.y, p.box.y, LINE));
};

/** The boxes an arrow leads to or from: those the file says it joins, else those its ends stand at. */
function joined(s: SlideModel, boxes: readonly PieceModel[]): Set<PieceModel> {
  const out = new Set<PieceModel>();
  for (const a of every(s.pieces).filter(isArrow)) {
    const ids = [a.connector?.start, a.connector?.end];
    const { x, y, w, h } = a.box;
    const touches = (b: Frame): boolean => x <= b.x + b.w + REACH && x + w >= b.x - REACH && y <= b.y + b.h + REACH && y + h >= b.y - REACH;
    for (const b of boxes) if (ids.includes(b.fileId) || touches(b.box)) out.add(b);
  }
  return out;
}

const named = (ps: readonly PieceModel[]): string => some(ps.map((p) => `"${cut(pieceWords(p), 24)}"`));

/** A new box of the kind that arrows joined, each of them, and that none joins. */
function unjoined(at: string, was: SlideModel, now: SlideModel): Finding[] {
  const before = boxesOn(was);
  const linked = joined(was, before);
  const forms = new Map([...Map.groupBy(before, (p) => p.geometry)].filter(([, ps]) => ps.length >= ALIKE && ps.every((p) => linked.has(p))));
  const boxes = boxesOn(now);
  const links = joined(now, boxes);
  const alone = boxes.filter(isNew(before)).filter((p) => !links.has(p) && (forms.get(p.geometry) ?? []).some((o) => sized(o.box, p.box)));
  if (alone.length === 0) return [];
  const one = alone.length === 1;
  return [{
    key: `unjoined ${at} ${alone.map(pieceWords).join("|")}`,
    at,
    seen: `${one ? "the new box" : "the new boxes"} ${named(alone)} ${one ? "has" : "have"} no arrow to or from ${one ? "it" : "them"}, where arrows join every other box`,
    fix: `Draw the arrows that lead to ${one ? "it" : "them"} and on`,
    rank: 1,
  }];
}

/** How a box is drawn otherwise than `others`, which are all alike in it; null where it is as they are. */
function unlike(p: PieceModel, others: readonly PieceModel[]): string | null {
  const all = (is: (o: PieceModel) => boolean): boolean => others.every(is);
  const [form] = others.map((o) => o.geometry);
  if (all((o) => o.geometry === form) && p.geometry !== form && /round/iu.test(form ?? "") !== /round/iu.test(p.geometry ?? "")) return /round/iu.test(form ?? "") ? "has square corners, where theirs are round" : "has round corners, where theirs are square";
  if (all(filled) && !filled(p)) return "has no fill, where they have one";
  return all((o) => o.outline) && !p.outline && all((o) => !filled(o)) ? "has no frame, where they have one" : null;
}

/** A new box in a row or a column of like boxes that it is drawn unlike. */
const unlikeRow = (at: string, was: SlideModel, now: SlideModel): Finding[] => {
  const boxes = boxesOn(now);
  const fresh = boxes.filter(isNew(boxesOn(was)));
  const stood = boxes.filter((p) => !fresh.includes(p));
  return fresh.flatMap((p): Finding[] => {
    const row = stood.filter((o) => inRow(o.box, p.box) && sized(o.box, p.box));
    const how = row.length >= ALIKE ? unlike(p, row) : null;
    if (how === null) return [];
    const words = pieceWords(p);
    return [{ key: `unlike ${at} ${words}`, at, seen: `the new box "${cut(words, 32)}" ${how}: ${named(row)}`, fix: "Make it from a copy of one of them", rank: 2 }];
  });
};

/** The boxes of a new slide drawn otherwise than those with the same words in the same place of the deck's others. */
function unlikeOthers(at: string, now: SlideModel, others: readonly SlideModel[]): Finding[] {
  const same = (p: PieceModel): PieceModel[] =>
    others.flatMap((s) => boxesOn(s).filter((o) => pieceWords(o) === pieceWords(p) && near(o.box.x, p.box.x, INCH / 2) && near(o.box.y, p.box.y, INCH / 2)).slice(0, 1));
  const odd = boxesOn(now).flatMap((p) => {
    const as = same(p);
    const how = as.length >= ALIKE ? unlike(p, as) : null;
    return how === null ? [] : [{ p, how }];
  });
  const [first] = odd;
  if (first === undefined) return [];
  const how = first.how.replace("where they have", "where the other slides' has").replace("theirs are", "the other slides' are");
  const seen = odd.length === 1 ? `the box ${named([first.p])} ${how}` : `the boxes ${named(odd.map((o) => o.p))} ${how.replace("has", "have")}`;
  return [{ key: `unlike others ${at}`, at, seen, fix: "Copy them from one of those slides", rank: 2 }];
}

/** The share of a box that lies on a picture for its words to be read on it. */
const ON = 0.7;
const over = (p: Frame, on: Frame): number => {
  const [w, h] = [Math.min(p.x + p.w, on.x + on.w) - Math.max(p.x, on.x), Math.min(p.y + p.h, on.y + on.h) - Math.max(p.y, on.y)];
  return w <= 0 || h <= 0 || p.w * p.h === 0 ? 0 : (w * h) / (p.w * p.h);
};
/** A colour that lets nothing through. */
const solid = ({ fill }: PieceModel): boolean => typeof fill === "object" && !("mods" in fill && fill.mods.some((m) => m.startsWith("alpha")));

/** Words that stand on a picture in a filled box of their own, where words on it stood on the picture itself. */
function boxed(at: string, was: SlideModel, now: SlideModel): Finding[] {
  const onPicture = (s: SlideModel): PieceModel[] => {
    const pictures = every(s.pieces).filter((p) => p.kind === "picture");
    return every(s.pieces).filter((p) => p.kind !== "picture" && pieceWords(p) !== "" && pictures.some((q) => over(p.box, q.box) >= ON));
  };
  const before = onPicture(was);
  const put = before.length === 0 || before.some(filled) ? [] : onPicture(now).filter(solid);
  if (put.length === 0) return [];
  const one = put.length === 1;
  return [{
    key: `boxed ${at} ${put.map(pieceWords).join("|")}`,
    at,
    seen: `${named(put)} ${one ? "stands in a filled box" : "stand in filled boxes"} on the picture, where the words on it stood on the picture itself`,
    fix: `Take the ${one ? "fill" : "fills"} off, and set the words in a colour that reads on the picture`,
    rank: 2,
  }];
}

/** `before`: the old deck's slide each of the new one's is; undefined for a new slide. */
export const besideFindings = (now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] =>
  now.slides.flatMap((s) => {
    const [at, was] = [slideName(now, s), before(s)];
    if (was !== undefined) return [...unjoined(at, was, s), ...unlikeRow(at, was, s), ...boxed(at, was, s)];
    return unlikeOthers(at, s, now.slides.filter((o) => before(o) !== undefined));
  });
