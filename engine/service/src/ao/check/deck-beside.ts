// A box put on a slide that is unlike those it stands among: one that no arrow joins where arrows join all the others,
// one in a row of like boxes with other corners, no fill or no frame, one of a new slide drawn otherwise than the box
// with the same words in the same place of the deck's other slides, and one filled on a picture whose words had none.
// Of a row that marks on each slide the box the slide belongs to, the marked one is not told.
import { effectivePara, type DeckModel, type PieceModel, type SlideModel } from "../../core/pml/index.ts";
import { strayEnds } from "./deck-left-ends.ts";
import { every, pieceWords, slideName } from "./deck-things.ts";
import { cut, listed, some, type Finding } from "./things.ts";

const INCH = 914_400;
/** How far an arrow's end stands from a box it leads to, at most, where the file does not say what it joins. */
const REACH = 0.15 * INCH;
/** How far out of line boxes of one row or column stand, at most, and how unlike their sizes are. */
const LINE = 0.08 * INCH;
const SIZE = 0.1;
const KIN = 1.5;
/** Boxes alike from which another is told to be unlike them; slides that hold the same box. */
const ALIKE = 3;

type Frame = PieceModel["box"];
const near = (a: number, b: number, by: number): boolean => Math.abs(a - b) <= by;
const sized = (a: Frame, b: Frame): boolean => near(a.w, b.w, SIZE * Math.max(a.w, b.w)) && near(a.h, b.h, SIZE * Math.max(a.h, b.h));
/** Of one kind to the eye: as high or as wide as the other, and not half as large again the other way. */
const kin = (a: Frame, b: Frame): boolean => {
  const [w, h] = [Math.max(a.w, b.w) / Math.min(a.w, b.w), Math.max(a.h, b.h) / Math.min(a.h, b.h)];
  return Math.max(w, h) < KIN && Math.min(w, h) <= 1 + SIZE;
};
const inRow = (a: Frame, b: Frame): boolean => (near(a.y, b.y, LINE) && near(a.h, b.h, LINE)) || (near(a.x, b.x, LINE) && near(a.w, b.w, LINE));

const isBox = (p: PieceModel): boolean => (p.kind === "shape" || p.kind === "text") && p.placeholder === null && !p.hidden && p.boxFrom === "slide" && p.connector === null && !isArrow(p);
const isArrow = (p: PieceModel): boolean => p.connector !== null || /arrow|chevron/iu.test(p.geometry ?? "");
/** What a slide joins its boxes with: plain lines where none of them has a head, as in a chart of who leads whom. */
const joinWord = (s: SlideModel): "arrow" | "line" => (every(s.pieces).filter(isArrow).some(({ connector: c }) => c === null || c.heads.start === true || c.heads.end === true) ? "arrow" : "line");
export const filled = (p: PieceModel): boolean => p.fill !== "none" && !(p.fill === "inherited" && (p.style?.fill ?? null) === null);

/** Boxes with words, and those among them the old slide does not hold. */
export const boxesOn = (s: SlideModel): PieceModel[] => every(s.pieces).filter((p) => isBox(p) && pieceWords(p) !== "");
export const isNew = (was: readonly PieceModel[]): ((p: PieceModel) => boolean) => {
  const words = new Set(was.map(pieceWords));
  return (p) => !words.has(pieceWords(p)) && !was.some((o) => o.fileId === p.fileId && sized(o.box, p.box) && near(o.box.x, p.box.x, LINE) && near(o.box.y, p.box.y, LINE));
};

/** The boxes an arrow leads to or from: those the file says it joins, else those its ends stand at. One joined at both ends touches no other: its box may be left from where its shapes stood. */
function joined(s: SlideModel, boxes: readonly PieceModel[]): Set<PieceModel> {
  const out = new Set<PieceModel>();
  for (const a of every(s.pieces).filter(isArrow)) {
    const ids = [a.connector?.start, a.connector?.end];
    const { x, y, w, h } = a.box;
    const touches = (b: Frame): boolean => x <= b.x + b.w + REACH && x + w >= b.x - REACH && y <= b.y + b.h + REACH && y + h >= b.y - REACH;
    const loose = ids.some((id) => id == null);
    for (const b of boxes) if (ids.includes(b.fileId) || (loose && touches(b.box))) out.add(b);
  }
  return out;
}

export const named = (ps: readonly PieceModel[]): string => some(ps.map((p) => `"${cut(pieceWords(p), 24)}"`));

/** Words alone, with neither ground nor frame. */
const bare = (p: PieceModel): boolean => !filled(p) && !p.outline;

/** A new box of the kind that arrows joined, each of them, and that none joins. Bare words under boxes that are drawn are of another kind. */
function unjoined(at: string, was: SlideModel, now: SlideModel): Finding[] {
  const before = boxesOn(was);
  const linked = joined(was, before);
  const forms = new Map([...Map.groupBy(before, (p) => p.geometry)].filter(([, ps]) => ps.length >= ALIKE && ps.every((p) => linked.has(p))));
  const boxes = boxesOn(now);
  // A line that ends at a new box and is joined to another shape is told as that.
  const links = new Set([...joined(now, boxes), ...strayEnds(now, was).map((x) => x.at)]);
  const alone = boxes.filter(isNew(before)).filter((p) => !links.has(p) && (forms.get(p.geometry) ?? []).some((o) => kin(o.box, p.box) && (bare(o) || !bare(p))));
  if (alone.length === 0) return [];
  const one = alone.length === 1;
  const word = joinWord(was);
  return [{
    key: `unjoined ${at} ${alone.map(pieceWords).join("|")}`,
    at,
    seen: `${one ? "the new box" : "the new boxes"} ${named(alone)} ${one ? "has" : "have"} no ${word} to or from ${one ? "it" : "them"}, where ${word}s join every other box`,
    fix: `Draw the ${word}s that lead to ${one ? "it" : "them"} and on`,
    rank: 1,
  }];
}

/** What a box has otherwise than those it is held against, and what is said of them. */
interface Unlike {
  readonly own: string;
  readonly theirs: string;
}

/** How a box is drawn otherwise than `others`, which are all alike in it; null where it is as they are. */
function unlike(p: PieceModel, others: readonly PieceModel[]): Unlike | null {
  const all = (is: (o: PieceModel) => boolean): boolean => others.every(is);
  const [form] = others.map((o) => o.geometry);
  if (all((o) => o.geometry === form) && p.geometry !== form && /round/iu.test(form ?? "") !== /round/iu.test(p.geometry ?? "")) return /round/iu.test(form ?? "") ? { own: "square corners", theirs: "are round" } : { own: "round corners", theirs: "are square" };
  if (all(filled) && !filled(p)) return { own: "no fill", theirs: "have one" };
  return all((o) => o.outline) && !p.outline && all((o) => !filled(o)) ? { own: "no frame", theirs: "have one" } : null;
}

/** How a box is drawn otherwise than all others of its row or column, of whatever length; null where it is not, or they are few. */
function unlikeIts(p: PieceModel, boxes: readonly PieceModel[]): string | null {
  const row = boxes.filter((o) => o !== p && inRow(o.box, p.box));
  return row.length < ALIKE - 1 ? null : (unlike(p, row)?.own ?? null);
}

/** Whether a box is unlike its row to mark the slide's place in it, as a chapter's tile: another of the row is so on another slide. */
function marksPlace(deck: DeckModel, s: SlideModel, p: PieceModel): boolean {
  const how = unlikeIts(p, boxesOn(s));
  const marks = (boxes: readonly PieceModel[]): boolean => boxes.some((o) => inRow(o.box, p.box) && pieceWords(o) !== pieceWords(p) && unlikeIts(o, boxes) === how);
  return how !== null && deck.slides.some((o) => o !== s && marks(boxesOn(o)));
}

/** Whether a box is framed in a row of boxes that are filled and have no frame, as one that is planned only is drawn. */
const isPlanned = (p: PieceModel, row: readonly PieceModel[]): boolean => p.outline && !filled(p) && row.every((o) => filled(o) && !o.outline);

/** A new box in a row or a column of like boxes that it is drawn unlike. */
const unlikeRow = (at: string, deck: DeckModel, was: SlideModel, now: SlideModel): Finding[] => {
  const boxes = boxesOn(now);
  const fresh = boxes.filter(isNew(boxesOn(was)));
  const stood = boxes.filter((p) => !fresh.includes(p));
  return fresh.flatMap((p): Finding[] => {
    const row = stood.filter((o) => inRow(o.box, p.box) && sized(o.box, p.box));
    const how = row.length >= ALIKE ? unlike(p, row) : null;
    if (how === null || isPlanned(p, row) || marksPlace(deck, now, p)) return [];
    const words = pieceWords(p);
    return [{ key: `unlike ${at} ${words}`, at, seen: `the new box "${cut(words, 32)}" has ${how.own}, where ${how.theirs.startsWith("are") ? "theirs" : "they"} ${how.theirs}: ${named(row)}`, fix: "Make it from a copy of one of them", rank: 2 }];
  });
};

/** A box and the slide it stands on. */
interface Placed {
  readonly s: SlideModel;
  readonly p: PieceModel;
}

const SIDES = { l: "at the left", just: "at the left", dist: "at the left", ctr: "in the middle", r: "at the right" } as const;

/** Where the words of a box begin, by its first paragraph; null where they run from the right. */
function sideOf(deck: DeckModel, { s, p }: Placed): string | null {
  const pathTo = (ps: readonly PieceModel[]): number[] | null => {
    for (const [i, q] of ps.entries()) {
      const under = q === p ? [] : pathTo(q.children);
      if (under !== null) return [i, ...under];
    }
    return null;
  };
  const { align, rtl } = effectivePara(deck, s, { piece: pathTo(s.pieces) ?? [] }, 0);
  return rtl ? null : SIDES[align];
}

/** What else a box that is drawn otherwise has unlike the others: its outline, which most of them have as the one a slide is at is filled, and where its words begin. */
function besides(deck: DeckModel, box: Placed, others: readonly Placed[], how: Unlike): Unlike[] {
  const [own, theirs] = [sideOf(deck, box), new Set(others.map((o) => sideOf(deck, o)))];
  const [side] = theirs;
  return [
    ...(how.own !== "no frame" && !box.p.outline && others.filter((o) => o.p.outline).length * 2 > others.length ? [{ own: "no outline", theirs: "an outline" }] : []),
    ...(own !== null && side != null && theirs.size === 1 && side !== own ? [{ own: `words ${own}`, theirs: `words ${side}` }] : []),
  ];
}

/** The boxes of a slide drawn otherwise than those with the same words in the same place of `others`, and how. */
function oddOn(deck: DeckModel, now: SlideModel, others: readonly SlideModel[]): { readonly boxes: string; readonly one: boolean; readonly how: string } | null {
  const same = (p: PieceModel): Placed[] =>
    others.flatMap((s) => boxesOn(s).filter((o) => pieceWords(o) === pieceWords(p) && near(o.box.x, p.box.x, INCH / 2) && near(o.box.y, p.box.y, INCH / 2)).slice(0, 1).map((o) => ({ s, p: o })));
  const odd = boxesOn(now).flatMap((p) => {
    const as = same(p);
    const how = as.length >= ALIKE ? unlike(p, as.map((o) => o.p)) : null;
    return how === null || marksPlace(deck, now, p) ? [] : [{ p, how, more: besides(deck, { s: now, p }, as, how) }];
  });
  const [first] = odd;
  if (first === undefined) return null;
  const more = first.more.filter((m) => odd.every((o) => o.more.some((x) => x.own === m.own && x.theirs === m.theirs)));
  const theirs = `${first.how.theirs}${more.length === 0 ? "" : `, with ${listed(more.map((m) => m.theirs))}`}`;
  return { boxes: named(odd.map((o) => o.p)), one: odd.length === 1, how: `${listed([first.how.own, ...more.map((m) => m.own)])}, where the other slides' ${theirs}` };
}

/** The new slides whose boxes are drawn otherwise than the same ones of the deck's others; slides alike in it are one line. */
function unlikeOthers(deck: DeckModel, fresh: readonly SlideModel[], others: readonly SlideModel[]): Finding[] {
  const odd = fresh.flatMap((s) => {
    const x = oddOn(deck, s, others);
    return x === null ? [] : [{ s, seen: `the ${x.one ? "box" : "boxes"} ${x.boxes} ${x.one ? "has" : "have"} ${x.how}` }];
  });
  return [...Map.groupBy(odd, (o) => o.seen)].map(([seen, on]) => {
    const [first] = on;
    const at = on.length === 1 && first !== undefined ? slideName(deck, first.s) : `slides ${some(on.map((o) => String(deck.slides.indexOf(o.s) + 1)))}`;
    return { key: `unlike others ${at}`, at, seen, fix: "Copy them from one of those slides", rank: 2 };
  });
}

/** The share of a box that lies on a picture for its words to be read on it. */
const ON = 0.7;
const over = (p: Frame, on: Frame): number => {
  const [w, h] = [Math.min(p.x + p.w, on.x + on.w) - Math.max(p.x, on.x), Math.min(p.y + p.h, on.y + on.h) - Math.max(p.y, on.y)];
  return w <= 0 || h <= 0 || p.w * p.h === 0 ? 0 : (w * h) / (p.w * p.h);
};
/** A colour that lets nothing through. */
const solid = ({ fill }: PieceModel): boolean => typeof fill === "object" && !("mods" in fill && fill.mods.some((m) => m.startsWith("alpha")));

/** Letters of a sign at most, "3", which has its ground as a pin on a map has. */
const SIGN = 3;

/** New words that stand on a picture in a filled box of their own, where words on it stood on the picture itself. */
function boxed(at: string, was: SlideModel, now: SlideModel): Finding[] {
  const onPicture = (s: SlideModel): PieceModel[] => {
    const pictures = every(s.pieces).filter((p) => p.kind === "picture");
    return every(s.pieces).filter((p) => p.kind !== "picture" && pieceWords(p) !== "" && pictures.some((q) => over(p.box, q.box) >= ON));
  };
  const before = onPicture(was);
  const stood = new Set(before.map(pieceWords));
  const put = before.length === 0 || before.some(filled) ? [] : onPicture(now).filter((p) => solid(p) && !stood.has(pieceWords(p)) && pieceWords(p).length > SIGN);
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
export function besideFindings(now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  const onOld = now.slides.flatMap((s) => {
    const [at, was] = [slideName(now, s), before(s)];
    return was === undefined ? [] : [...unjoined(at, was, s), ...unlikeRow(at, now, was, s), ...boxed(at, was, s)];
  });
  const [old, fresh] = [true, false].map((is) => now.slides.filter((s) => (before(s) !== undefined) === is));
  return [...onOld, ...unlikeOthers(now, fresh ?? [], old ?? [])];
}
