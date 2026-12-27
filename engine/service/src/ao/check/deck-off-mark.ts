// A label that stood centred on an upright line, or over or under a small mark, and stands to one side of it since a
// script moved the two by different amounts: the word "Today" beside the dashed line of a plan, a milestone's day beside
// its dot. Told where both are the pieces they were and the label still stands at the same end of its line.
import { effectivePara, type DeckModel, type PieceModel, type SlideModel, type TextAt } from "../../core/pml/index.ts";
import { pieceWords, slideName } from "./deck-things.ts";
import { cut, type Finding } from "./things.ts";

/** In EMU: how far off its line a middle stands on it still (1 pt), and from where a person sees it beside it (6 pt). */
const [ON, OFF] = [12_700, 76_200];
/** How far over or under the end of a line its label stands at the most, 18 pt; how wide a line is, 4 pt, and a mark, 36 pt. */
const [GAP, THIN, SMALL] = [228_600, 50_800, 457_200];
/** How many times as high as wide a line, or a dash of it, is. */
const UPRIGHT = 4;
const LABEL = 40;
/** Whether a piece is drawn as a card, whose edge a line ends at as well further along. */
const isCard = ({ outline, fill, style }: PieceModel): boolean => outline || (fill !== "none" && (fill !== "inherited" || (style?.fill ?? null) !== null));
const reaches = (line: Seen, { piece: { box } }: Seen): boolean => line.mid >= box.x && line.mid <= box.x + box.w;
const PT = 12_700;

interface Seen {
  readonly piece: PieceModel;
  readonly at: TextAt;
  readonly words: string;
  readonly mid: number;
}
const seenOn = (pieces: readonly PieceModel[], path: readonly number[] = []): Seen[] =>
  pieces.flatMap((piece, k) => {
    if (piece.hidden) return [];
    const at = [...path, k];
    return [...(piece.kind === "group" ? [] : [{ piece, at: { piece: at }, words: pieceWords(piece).trim(), mid: piece.box.x + piece.box.w / 2 }]), ...seenOn(piece.children, at)];
  });

type Kind = "line" | "mark";
/** Whether a piece without words is an upright line, a dash of one, or a small mark. */
function kindOf({ piece: { kind, box, geometry, rotation }, words }: Seen): Kind | null {
  if (words !== "" || rotation % 180 !== 0 || (kind !== "shape" && kind !== "connector")) return null;
  if (box.w <= THIN && box.h >= box.w * UPRIGHT && box.h > THIN) return "line";
  return kind === "shape" && geometry !== null && box.w > THIN && box.h > THIN && box.w <= SMALL && box.h <= SMALL ? "mark" : null;
}
/** Whether a label stands over, or under, a piece: next to that end, or across it. */
function endAt(label: Seen, { piece: { box } }: Seen): "over" | "under" | null {
  const [top, bottom] = [label.piece.box.y, label.piece.box.y + label.piece.box.h];
  if (top >= box.y + box.h - ON && top - box.y - box.h <= GAP) return "under";
  return bottom <= box.y + ON && box.y - bottom <= GAP ? "over" : null;
}

interface Tied {
  readonly label: Seen;
  readonly marks: readonly Seen[];
  readonly kind: Kind;
  readonly end: "over" | "under";
}
/** The labels of a slide that stand centred at an end of one line, or over or under one mark. */
function tiedOn(deck: DeckModel, s: SlideModel): Tied[] {
  const all = seenOn(s.pieces);
  const marks = all.flatMap((m) => { const kind = kindOf(m); return kind === null ? [] : [{ m, kind }]; });
  return all.flatMap((label): Tied[] => {
    if (label.words === "" || label.words.length > LABEL || label.piece.placeholder !== null || label.piece.rotation !== 0) return [];
    if (label.piece.text?.paragraphs.some((p, k) => p.runs.length > 0 && effectivePara(deck, s, label.at, k).align !== "ctr") !== false) return [];
    const near = marks.filter(({ m }) => Math.abs(m.mid - label.mid) <= ON).flatMap(({ m, kind }) => { const end = endAt(label, m); return end === null ? [] : [{ m, kind, end }]; });
    const [first, ...more] = near;
    // The dashes of a line stand one over another; the label is at the end of the last.
    return first === undefined || more.length > 0 ? [] : [{ label, marks: [first.m], kind: first.kind, end: first.end }];
  });
}

/** `before`: the old slide that each of the new deck's is. */
export function offMark(was: DeckModel, now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  return now.slides.flatMap((s) => {
    const then = before(s);
    const tied = then === undefined ? [] : tiedOn(was, then);
    if (tied.length === 0) return [];
    const all = seenOn(s.pieces);
    const only = (old: Seen): Seen | undefined => {
      const same = all.filter((x) => x.piece.fileId === old.piece.fileId && x.piece.kind === old.piece.kind);
      return same.length === 1 ? same[0] : undefined;
    };
    const parted = tied.flatMap((t) => {
      const [label, mark] = [only(t.label), only(t.marks[0] as Seen)];
      if (label === undefined || mark === undefined || label.words === "" || kindOf(mark) !== t.kind || endAt(label, mark) !== t.end) return [];
      if (t.kind === "line" && isCard(label.piece) && reaches(mark, label)) return [];
      const off = label.mid - mark.mid;
      // One that stands on another line or mark now went over to it.
      const isElsewhere = all.some((x) => x !== mark && kindOf(x) !== null && Math.abs(x.mid - label.mid) <= ON && endAt(label, x) !== null);
      return Math.abs(off) < OFF || isElsewhere ? [] : [{ ...t, label, off }];
    });
    // Labels that all stand to one side of their marks by the same step were set there.
    const [first, ...more] = parted;
    if (first === undefined || (parted.length === tied.length && more.length > 0 && more.every((p) => Math.abs(p.off - first.off) <= ON))) return [];
    return parted.map(({ label, off, kind, end }): Finding => {
      const [by, side] = [Math.round(Math.abs(off) / PT), off < 0 ? "left" : "right"];
      return {
        key: `off mark ${slideName(now, s)} ${label.words}`,
        at: `${slideName(now, s)}, "${cut(label.words, 30)}"`,
        seen: `it stood centred ${end} its ${kind}, and stands ${by} pt to the ${side} of it now`,
        fix: `Move it ${by} pt to the ${side === "left" ? "right" : "left"}, or its ${kind} to it, whichever stands wrong`,
        rank: 2,
      };
    });
  });
}
