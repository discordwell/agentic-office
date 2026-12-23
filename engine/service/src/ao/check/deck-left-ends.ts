// Lines joined to a shape that a script has moved, and that still end where it stood. PowerPoint draws a line as the
// file stores it until somebody moves one of its shapes; LibreOffice leads it to the shape as it opens the file, so its
// pages show nothing of this.
import { joinedOn, seenBox, siteOf, sitesOf, stoodOf, type Joined, type Point, type Stood, type Tie } from "../../core/connect/index.ts";
import type { DeckModel, SlideModel } from "../../core/pml/index.ts";
import { pieceWords, slideName } from "./deck-things.ts";
import { foursided } from "./deck-unglued.ts";
import { cut, some, type Finding } from "./things.ts";

/** How far from its site an end stands at it, in EMU (0.03 in), and from where a person sees it stand off (0.15 in). */
const AT = 27_432;
const OFF = 137_160;
const INCH = 914_400;

interface End {
  readonly line: Joined;
  readonly which: "start" | "end";
  readonly tie: Tie;
  /** How far the stored end is from the place on the shape it is joined to, and from the shape's own box, in EMU. */
  readonly off: number;
  readonly beside: number;
}

const endsOf = (line: Joined): End[] =>
  (["start", "end"] as const).flatMap((which) => {
    const tie = line[which];
    const at = which === "start" ? line.path[0] : line.path.at(-1);
    if (tie === null || at === undefined || sitesOf(tie.on).length === 0) return [];
    return [{ line, which, tie, off: apart(siteOf(tie.on, tie.glue).at, at), beside: outside(tie.on, at) }];
  });

const apart = ([ax, ay]: Point, [bx, by]: Point): number => Math.hypot(ax - bx, ay - by);
function outside(on: Stood, [x, y]: Point): number {
  const { l, t, r, b } = seenBox(on.xfrm, on.groups);
  return Math.hypot(Math.max(l - x, 0, x - r), Math.max(t - y, 0, y - b));
}

const linesOn = (s: SlideModel): End[] => joinedOn(stoodOf(s.pieces).filter((x) => !x.piece.hidden)).flatMap(endsOf);
const same = (a: End, b: End): boolean => a.which === b.which && a.line.c.piece.fileId === b.line.c.piece.fileId && a.tie.on.piece.fileId === b.tie.on.piece.fileId;

/** python-pptx leads it there with one call: no turn, no group, and a shape with one site a side. */
const plain = ({ line, tie }: End): boolean => line.c.xfrm.rot === 0 && line.c.groups.length === 0 && tie.on.groups.length === 0 && foursided(tie.on);

/** `before`: the slide of the old deck that each of the new one is. */
export function leftEnds(now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  return now.slides.flatMap((s) => {
    const off = s.hidden ? [] : linesOn(s).filter((e) => e.off > OFF);
    if (off.length === 0) return [];
    const then = before(s);
    const old = then === undefined ? [] : linesOn(then);
    // One that met its shape before counts; so does a new one that ends clear of its shape's box, whatever its sites.
    const fresh = off.filter((e) => {
      const was = old.find((o) => same(o, e));
      return was === undefined ? e.beside > OFF : was.off <= AT;
    });
    const [first] = fresh;
    if (first === undefined) return [];
    const lines = new Set(fresh.map((e) => e.line)).size;
    const names = [...new Set(fresh.map((e) => pieceWords(e.tie.on.piece) || e.tie.on.piece.name))].map((n) => `"${cut(n, 24)}"`);
    const far = Math.max(...fresh.map((e) => e.off)) / INCH;
    const how = fresh.every(plain)
      ? "python-pptx: call begin_connect(shape, side) or end_connect(shape, side) on it again, which moves that end; side 0 is the top, 1 the left, 2 the bottom, 3 the right"
      : "a:off, a:ext and the flips in its p:spPr, so that its end stands at the shape's connection site";
    return [{
      key: `left ends ${slideName(now, s)}`,
      at: slideName(now, s),
      seen: `${lines === 1 ? "the line" : `${lines} lines`} joined to ${some(names)} ${lines === 1 ? "does" : "do"} not reach ${names.length === 1 ? "it" : "them"}, by ${far.toFixed(1)} in${fresh.length === 1 ? "" : " at most"}: PowerPoint draws a line where the file stores it until somebody moves its shape. LibreOffice leads it to the shape, so its pages do not show this`,
      fix: `Lead ${lines === 1 ? "it" : "each"} to where its shape stands now (${how})`,
      rank: 1 as const,
    }];
  });
}
