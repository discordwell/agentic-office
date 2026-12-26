// Lines joined to a shape that a script has moved, and that still end where it stood. PowerPoint draws a line as the
// file stores it, joined or not; LibreOffice leads it to the shape as it opens the file, so its pages show nothing of
// this. So also a new line that ends at one shape and is joined to another, as a script leaves it that copies a line
// and moves the copy: LibreOffice draws it over the one it was copied from.
import { joinedOn, seenBox, siteOf, sitesOf, stoodOf, type Joined, type Point, type Stood, type Tie } from "../../core/connect/index.ts";
import type { DeckModel, PieceModel, SlideModel } from "../../core/pml/index.ts";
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

/** An end of a new line that stands at a shape it is not joined to. */
interface Stray {
  readonly end: End;
  readonly at: PieceModel;
  /** Whether another line of the slide joins the same two shapes: the one it is a copy of. */
  readonly isCopy: boolean;
}

export function strayEnds(s: SlideModel, then: SlideModel | undefined): Stray[] {
  const all = stoodOf(s.pieces).filter((x) => !x.piece.hidden);
  const lines = joinedOn(all);
  const off = lines.flatMap(endsOf).filter((e) => e.off > OFF && e.beside > OFF);
  if (off.length === 0) return [];
  const old = then === undefined ? [] : linesOn(then);
  const shapes = all.filter((x) => x.piece.connector === null && x.piece.kind !== "group");
  const isTwin = (a: Joined, b: Joined): boolean => a !== b && (["start", "end"] as const).every((w) => a[w]?.on === b[w]?.on);
  return off.flatMap((end): Stray[] => {
    const at = end.which === "start" ? end.line.path[0] : end.line.path.at(-1);
    const twins = lines.filter((l) => isTwin(l, end.line));
    // A copy may have kept the number of the line it was made from.
    if (at === undefined || (old.some((o) => same(o, end)) && !twins.some((l) => l.c.piece.fileId === end.line.c.piece.fileId))) return [];
    const others = shapes.filter((x) => x !== end.line.start?.on && x !== end.line.end?.on && sitesOf(x).some((c) => apart(c.at, at) <= OFF));
    const [on] = others;
    return on === undefined || others.length > 1 ? [] : [{ end, at: on.piece, isCopy: twins.length > 0 }];
  });
}

const said = (p: PieceModel): string => `"${cut(pieceWords(p) || p.name, 24)}"`;

function strayFinding(at: string, strays: readonly Stray[]): Finding[] {
  const [first] = strays;
  if (first === undefined) return [];
  const one = strays.length === 1;
  const calls = [...new Set(strays.map(({ end }) => (end.which === "start" ? "begin_connect(shape, side)" : "end_connect(shape, side)")))];
  const how = strays.every(({ end }) => plain(end)) ? `python-pptx: ${calls.join(" or ")}, side 0 the top, 1 the left, 2 the bottom, 3 the right` : "a:stCxn or a:endCxn in its p:cNvCxnSpPr, with that shape's id";
  const goes = (s: Stray): string => (s.end.which === "start" ? "starts" : "ends");
  return [{
    key: `stray ends ${at}`,
    at,
    seen: `${one ? `the line that ${goes(first)} at ${said(first.at)} is joined to ${said(first.end.tie.on.piece)}` : `${strays.length} lines are joined to other shapes than those they stand at: the one that ${goes(first)} at ${said(first.at)} to ${said(first.end.tie.on.piece)}`}${first.isCopy ? ", as the line it was copied from" : ""}. LibreOffice draws it to that one, and PowerPoint does once somebody moves a shape`,
    fix: `Join ${one ? "it" : "each"} to the shape it stands at (${how})`,
    rank: 1,
  }];
}

/** `before`: the slide of the old deck that each of the new one is. */
export function leftEnds(now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Finding[] {
  return now.slides.flatMap((s) => {
    const then = before(s);
    const strays = s.hidden ? [] : strayEnds(s, then);
    const isStray = (e: End): boolean => strays.some(({ end }) => same(end, e));
    const off = s.hidden ? [] : linesOn(s).filter((e) => e.off > OFF && !isStray(e));
    const joinedElse = strayFinding(slideName(now, s), strays);
    if (off.length === 0) return joinedElse;
    const old = then === undefined ? [] : linesOn(then);
    // One that met its shape before counts; so does a new one that ends clear of its shape's box, whatever its sites.
    const fresh = off.filter((e) => {
      const was = old.find((o) => same(o, e));
      return was === undefined ? e.beside > OFF : was.off <= AT;
    });
    const [first] = fresh;
    if (first === undefined) return joinedElse;
    const lines = new Set(fresh.map((e) => e.line)).size;
    const names = [...new Set(fresh.map((e) => pieceWords(e.tie.on.piece) || e.tie.on.piece.name))].map((n) => `"${cut(n, 24)}"`);
    const far = Math.max(...fresh.map((e) => e.off)) / INCH;
    const how = fresh.every(plain)
      ? "python-pptx: call begin_connect(shape, side) or end_connect(shape, side) on it again, which moves that end; side 0 is the top, 1 the left, 2 the bottom, 3 the right"
      : "a:off, a:ext and the flips in its p:spPr, so that its end stands at the shape's connection site";
    return [...joinedElse, {
      key: `left ends ${slideName(now, s)}`,
      at: slideName(now, s),
      seen: `${lines === 1 ? "the line" : `${lines} lines`} joined to ${some(names)} ${lines === 1 ? "does" : "do"} not reach ${names.length === 1 ? "it" : "them"}, by ${far.toFixed(1)} in${fresh.length === 1 ? "" : " at most"}: PowerPoint draws a line where the file stores it. LibreOffice leads it to the shape, so its pages do not show this`,
      fix: `Lead ${lines === 1 ? "it" : "each"} to where its shape stands now (${how})`,
      rank: 1 as const,
    }];
  });
}
