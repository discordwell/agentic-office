// Where a connector that stands is drawn: its two ends and, of an elbow or a curve, the points its runs turn at, on the
// slide. The runs are the presets' (ECMA-376 Part 1, presetShapeDefinitions.xml): right, down, right, down, right in
// the connector's own box, each turn at its adjust's share of the width or the height, 50,000 where none is written.
// A curve is drawn along the runs of the elbow of its number.
import type { PieceModel, Xfrm } from "../pml/index.ts";
import type { Kind } from "./route.ts";
import { pieceSpace, put, type Point } from "./space.ts";

const TURNING = /^(bent|curved)Connector([2-5])$/u;

/** How a connector goes from end to end; a line of any other shape goes straight. */
export function kindOf(geometry: string | null): Kind {
  const m = TURNING.exec(geometry ?? "");
  if (m === null) return "straight";
  return m[1] === "bent" ? "elbow" : "curved";
}

/** The points of a connector in its own box, `cx` by `cy`, from its start to its end. */
function pointsIn(geometry: string | null, adjusts: Readonly<Record<string, number>>, cx: number, cy: number): Point[] {
  const runs = Number(TURNING.exec(geometry ?? "")?.[2] ?? 1);
  const turn = (n: number, side: number): number => ((adjusts[`adj${n}`] ?? 50_000) * side) / 100_000;
  const [x1, y2, x3] = [turn(1, cx), turn(2, cy), turn(3, cx)];
  const turns: Readonly<Record<number, readonly Point[]>> = {
    2: [[cx, 0]],
    3: [[x1, 0], [x1, cy]],
    4: [[x1, 0], [x1, y2], [cx, y2]],
    5: [[x1, 0], [x1, y2], [x3, y2], [x3, cy]],
  };
  return [[0, 0], ...(turns[runs] ?? []), [cx, cy]];
}

/** A connector's points on the slide, at `x` in `groups`, innermost first. */
export function drawnPath(
  p: Pick<PieceModel, "geometry" | "adjusts">,
  x: Xfrm,
  groups: readonly Xfrm[],
): Point[] {
  const m = pieceSpace(x, groups);
  return pointsIn(p.geometry, p.adjusts ?? {}, x.cx, x.cy).map((at) => put(m, at));
}
