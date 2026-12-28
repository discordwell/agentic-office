// Words that run past the foot of the band they are drawn on, with the size, or the paragraphs, that keep them on it; of
// a shape that stands half off its band, as a step over the line of its lane, with the place that is whole on it.
import type { Box, Emu } from "@agentic-office/types";
import { bodyWords } from "@agentic-office/service/ao/check";
import { union, type PieceExtent } from "@agentic-office/service/core/fit";
import type { PieceModel, TextBody } from "@agentic-office/service/core/pml";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import type { StillFault } from "@agentic-office/service/ao/found";
import { landsClear } from "@agentic-office/deck/found/deck-lands";
import { sizeWays } from "@agentic-office/deck/found/deck-size-ways";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

const PAST = /^its words run [\d.]+ in past the foot of the band they are drawn on, \{(\w+)\}$/u;
/** The two forms of what keeps them on it, as drawn.ts says it: a band has the room to be taller, or what is in its way. */
const TALLER = /a band ([\d.]+) in taller or a smaller size keeps them on it$/u;
const IN_THE_WAY = /a smaller size keeps them on it, (as a band .*)$/u;

const inch = (emu: number): string => (emu / 914_400).toFixed(2);

/** The box in which words that hang as these do end at the band's foot; null for words that a smaller size leaves at it. */
function upTo(foot: number, p: PieceModel, box: Box, words: Box): Box | null {
  const anchor = p.text?.bodyPr.autofit?.kind === "grow" ? "t" : (p.text?.bodyPr.anchor ?? "t");
  if (anchor === "t") return { ...box, h: (foot - box.y) as Emu };
  if (anchor !== "ctr") return null;
  const half = foot - (words.y + words.h / 2);
  return { ...box, y: (foot - 2 * half) as Emu, h: (2 * half) as Emu };
}

interface Own {
  readonly anchor: string;
  readonly piece: PieceModel;
  readonly path: readonly number[];
  readonly extent: PieceExtent;
  readonly text: TextBody;
  readonly words: Box;
  /** The box of the band, and the anchor it is named by. */
  readonly band: Box;
  readonly on: string;
}

function ownOf(s: Slide, f: StillFault): Own | null {
  const [anchor, on] = [f.key.split(">")[0] ?? "", PAST.exec(f.seen)?.[1] ?? ""];
  const placed = (a: string) => s.fit.all.find(([, at]) => at === s.at.get(a));
  const [piece, path, extent] = placed(anchor) ?? [];
  const band = placed(on)?.[2]?.box;
  const words = union(extent?.words ?? []);
  if (piece === undefined || piece.text === null || path === undefined || extent === undefined || extent.turned || band === undefined || words === null) return null;
  return { anchor, piece, path, extent, text: piece.text, words, band, on };
}

/** What stands a shape whole on the band that its foot runs off as its words do; null for words with no shape, or a higher one. */
function stoodOn(d: DrawnDeck, s: Slide, { anchor, piece, path, extent: { box }, band }: Own): string | null {
  if (piece.kind !== "shape" || path.length !== 1 || box.h > band.h || box.y + box.h <= band.y + band.h) return null;
  const top = band.y + (band.h - box.h) / 2;
  if (!landsClear(d, s, anchor, { x: 0, y: top - box.y })) return "move it up whole onto that band, and what stands in its way there aside";
  const joined = s.fit.all.some(([{ connector: c }]) => c !== null && (c.start === piece.fileId || c.end === piece.fileId));
  return `set its top at ${inch(top)} in, not ${inch(box.y)} in, which stands it whole on that band${joined ? ", and take the ends of its arrows along" : ""}`;
}

/** The place a little higher on the band at which the words of a text box end with it; null where they are higher than it, or meet a piece there. */
function raised(d: DrawnDeck, s: Slide, { anchor, piece, path, extent: { box }, words, band }: Own): string | null {
  if (piece.kind !== "text" || path.length !== 1) return null;
  const by = Math.ceil(((words.y + words.h - band.y - band.h) / 914_400) * 100) * 9_144;
  if (words.y - by < band.y || !landsClear(d, s, anchor, { x: 0, y: -by })) return null;
  return `set its top at ${inch(box.y - by)} in, not ${inch(box.y)} in, which stands its words whole on that band`;
}

/** The size, or the paragraphs to move, that keep the words on their band, and a taller band where it has the room. */
function kept(d: DrawnDeck, s: Slide, { piece, path, extent, text, words, band, on }: Own, fix: string): string | null {
  const box = upTo(band.y + band.h, piece, extent.box, words);
  const ways = box === null || box.h <= 0 ? null : sizeWays(d, s, { path, text, box, role: piece.placeholder?.type ?? null });
  if (ways === null) return null;
  const [taller, inTheWay] = [TALLER, IN_THE_WAY].map((is) => is.exec(fix)?.[1]);
  if (taller !== undefined) return `make {${on}} ${taller} in taller, or ${ways}, to keep them on it`;
  return inTheWay === undefined ? null : `${ways}, to keep them on it, ${inTheWay}`;
}

/** Words so few that none of them go to another slide: "Yes" beside an arrow. */
const FEW = 3;
/** What keeps a label on its band that has no free place a little higher on it. */
function moved({ piece }: Own, fix: string): string | null {
  const inTheWay = IN_THE_WAY.exec(fix)?.[1];
  return inTheWay === undefined || (piece.text !== null && bodyWords(piece.text).split(" ").length > FEW) ? null : `move it onto that band, clear of what stands there, or set its text smaller, ${inTheWay}`;
}

/** A fault of words past their band's foot, with what keeps them on it in place of "a smaller size". */
export function pastBand(d: DrawnDeck, s: Slide | null, f: StillFault): StillFault {
  const own = s === null ? null : ownOf(s, f);
  const fix = s === null || own === null ? null : (stoodOn(d, s, own) ?? raised(d, s, own) ?? moved(own, f.fix) ?? kept(d, s, own, f.fix));
  return fix === null ? f : { ...f, fix };
}

/** Whether words that run off their band run out of their own box too, which ends on the band: kept in the box, they are on it. */
export function boxHolds(s: Slide, f: StillFault, all: readonly StillFault[]): boolean {
  const own = PAST.test(f.seen) ? ownOf(s, f) : null;
  if (own === null || !all.some((o) => o.key === `${own.anchor}>overflows`)) return false;
  return own.extent.box.y + own.extent.box.h <= own.band.y + own.band.h;
}
