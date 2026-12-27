// A box put on a slide, or moved there, that misses its place or its look by what a script reckons wrongly: a little out
// of the line of its row, past the slide's edge, or in the theme's own colour where the boxes like it have another. And one
// that stood beside its slide, where nobody sees it, and has other words now.
import type { DeckModel, PieceModel, SlideModel } from "../../core/pml/index.ts";
import { boxesOn, filled, isNew, named } from "./deck-beside.ts";
import { pieceWords, slideName } from "./deck-things.ts";
import { cut, type Finding } from "./things.ts";

const INCH = 914_400;
/** What the eye sees of a box out of its line, and the part of its height or width from which on it is another row's. */
const SEEN = 0.025 * INCH;
const ROW = 0.35;
/** How far boxes that stand in one line may be off. */
const LEVEL = 0.01 * INCH;
/** Boxes in one line from which another is told to miss it; boxes of one colour from which another is told to have none of its own. */
const LINED = 2;
const ALIKE = 3;
const EDGE = 0.05 * INCH;

type Frame = PieceModel["box"];
const near = (a: number, b: number, by: number): boolean => Math.abs(a - b) <= by;
const sized = (a: Frame, b: Frame): boolean => near(a.w, b.w, 0.1 * Math.max(a.w, b.w)) && near(a.h, b.h, 0.1 * Math.max(a.h, b.h));
const inches = (emu: number): string => (emu / INCH).toFixed(2);

/** How far a box stands out of the row or the column it is one of, and beside which; null where it stands in it or is of none. */
function outOfLine({ box: b }: PieceModel, others: readonly PieceModel[]): { readonly by: number; readonly where: string; readonly row: readonly PieceModel[] } | null {
  const like = others.filter((o) => sized(o.box, b));
  const beside = like.filter(({ box: o }) => near(o.y, b.y, ROW * b.h) && (o.x >= b.x + b.w || o.x + o.w <= b.x));
  const under = like.filter(({ box: o }) => near(o.x, b.x, ROW * b.w) && (o.y >= b.y + b.h || o.y + o.h <= b.y));
  const off = (row: readonly PieceModel[], at: (f: Frame) => number, [less, more]: readonly [string, string]): ReturnType<typeof outOfLine> => {
    const [first] = row;
    const by = first === undefined ? 0 : at(b) - at(first.box);
    return first === undefined || row.length < LINED || !row.every((o) => near(at(o.box), at(first.box), LEVEL)) || Math.abs(by) < SEEN ? null : { by: Math.abs(by), where: by < 0 ? less : more, row };
  };
  return off(beside, (f) => f.y, ["higher", "lower"]) ?? off(under, (f) => f.x, ["further left", "further right"]);
}

/** How far a box with a colour reaches past an edge of the slide, and which; one without shows nothing there but its words. */
function pastEdge({ size }: DeckModel, p: PieceModel): { readonly by: number; readonly edge: string } | null {
  const b = p.box;
  const past = [[-b.x, "left"], [-b.y, "top"], [b.x + b.w - size.cx, "right"], [b.y + b.h - size.cy, "bottom"]] as const;
  const [by, edge] = past.toSorted(([a], [z]) => z - a)[0] ?? [0, ""];
  return by <= EDGE || !filled(p) || b.w >= size.cx || b.h >= size.cy ? null : { by, edge };
}

/** Whether a box has nothing on the slide. */
const isOff = ({ size }: DeckModel, { box: b }: PieceModel): boolean => b.x >= size.cx || b.y >= size.cy || b.x + b.w <= 0 || b.y + b.h <= 0;

const isOwn = ({ fill }: PieceModel): boolean => typeof fill === "object";

/** `before`: the old deck's slide each of the new one's is; undefined for a new slide. */
export function boxesAstray(now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  return now.slides.flatMap((s) => {
    const was = before(s);
    if (was === undefined) return [];
    const [at, boxes, olds] = [slideName(now, s), boxesOn(s), boxesOn(was)];
    const fresh = isNew(olds);
    const inPlace = (o: PieceModel, p: PieceModel): boolean => near(o.box.x, p.box.x, LEVEL) && near(o.box.y, p.box.y, LEVEL);
    const oldOf = (p: PieceModel): PieceModel | undefined =>
      olds.find((o) => o.fileId === p.fileId && o.name === p.name) ?? olds.find((o) => pieceWords(o) === pieceWords(p)) ?? olds.find((o) => inPlace(o, p) && sized(o.box, p.box));
    const stays = (p: PieceModel): boolean => {
      const o = oldOf(p);
      return o !== undefined && inPlace(o, p);
    };
    const stood = boxes.filter(stays);
    // One that was given a frame or another fill, and the others of its row not, is raised to be seen.
    const isMarked = (p: PieceModel): boolean => {
      const o = oldOf(p);
      return o !== undefined && (o.outline !== p.outline || JSON.stringify(o.fill) !== JSON.stringify(p.fill));
    };
    // Words that the change wrote where the deck keeps a box beside its slide.
    const unseen = s.pieces.filter((p) => boxes.includes(p) && isOff(now, p)).flatMap((p): Finding[] => {
      const [old, words] = [oldOf(p), pieceWords(p)];
      if (old === undefined || !isOff(now, old) || pieceWords(old) === words) return [];
      return [{ key: `unseen ${at} ${words}`, at, seen: `the box "${cut(words, 40)}", whose words were changed, stands wholly off the slide: no viewer sees it, and whoever gets the file reads it`, fix: "Take it out, or name it in your reply", rank: 2 }];
    });
    const astray = boxes.filter((p) => !stays(p)).flatMap((p): Finding[] => {
      const words = pieceWords(p);
      const name = `${fresh(p) ? "the new box" : "the box"} "${cut(words, 32)}"`;
      const line = outOfLine(p, stood);
      const old = oldOf(p);
      const past = pastEdge(now, p);
      const like = stood.filter((o) => sized(o.box, p.box) && o.geometry === p.geometry);
      const colours = new Set(like.map((o) => JSON.stringify(o.fill)));
      return [
        ...(line === null || (isMarked(p) && !line.row.some(isMarked)) || (old !== undefined && outOfLine(old, olds.filter((o) => o !== old)) !== null)
          ? []
          : [{ key: `out of line ${at} ${words}`, at, seen: `${name} stands ${inches(line.by)} in ${line.where} than ${named(line.row)}, in whose ${/er$/u.test(line.where) ? "row" : "column"} it is`, fix: "Set it level with them", rank: 2 as const }]),
        ...(past === null || (old !== undefined && pastEdge(now, old) !== null)
          ? []
          : [{ key: `box past edge ${at} ${words}`, at, seen: `${name} reaches ${inches(past.by)} in past the slide's ${past.edge} edge, and what is out there shows nowhere`, fix: "Move it in, or make the row narrower so that it fits", rank: 1 as const }]),
        ...(fresh(p) && !isOwn(p) && p.fill === "inherited" && (p.style?.fill ?? null) !== null && like.length >= ALIKE && like.every(isOwn) && colours.size === 1
          ? [{ key: `theme colour ${at} ${words}`, at, seen: `${name} has the theme's own colour, where ${named(like)} have one that was set on each of them`, fix: "Make it from a copy of one of them", rank: 2 as const }]
          : []),
      ];
    });
    return [...unseen, ...astray];
  });
}
