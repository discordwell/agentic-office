// A path a page's content builds and paints, or sets as its clip: the bytes it takes, from the first operator that
// builds it to the one that ends it, and the box it fills in user space.
import type { Token } from "../fill/decode.ts";
import type { Drawer, Matrix } from "./walk.ts";

export interface PathDrawn {
  readonly in: Drawer;
  readonly at: number;
  readonly end: number;
  /** Lower left, then upper right, in user space, without the width of its stroke. */
  readonly box: readonly [number, number, number, number];
  readonly ctm: Matrix;
  /** It bounds what is drawn after it. */
  readonly clips: boolean;
  /** Painted, not only a clip. */
  readonly painted: boolean;
  /** The part of its box that is filled and shows, and how light with, 0 for black to 1 (null: not known); null where it is not filled. */
  readonly filled: { readonly box: readonly [number, number, number, number]; readonly light: number | null } | null;
  /** Painted with a tile that has a content of its own. */
  readonly tiled?: true;
}

const BUILDS: ReadonlySet<string> = new Set(["m", "l", "c", "v", "y", "h", "re"]);

/** The path under way as the content's operators come. */
export class PathWalk {
  private from: { readonly in: Drawer; readonly at: number } | null = null;
  private clips = false;
  private inText = false;
  private xs: number[] = [];
  private ys: number[] = [];

  /** Hears an operator; the path it ends, one built outside a text object and in one stream. */
  hears(op: string, ops: readonly Token[], where: { readonly in: Drawer; readonly at: number; readonly end: number }, ctm: Matrix, paints: boolean): Omit<PathDrawn, "filled"> | null {
    if (op === "BT" || op === "ET") this.inText = op === "BT";
    if (op === "W" || op === "W*") this.clips = true;
    if (BUILDS.has(op)) this.builds(op, ops.flatMap((t) => (t.t === "num" ? [t.v] : [])), where, ctm);
    if (!paints && op !== "n") return null;
    const { from, clips, xs, ys } = this;
    [this.from, this.clips, this.xs, this.ys] = [null, false, [], []];
    if (from === null || xs.length === 0 || this.inText || !same(from.in, where.in)) return null;
    return { in: from.in, at: from.at, end: where.end, box: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)], ctm, clips, painted: op !== "n" };
  }

  private builds(op: string, n: readonly number[], where: { readonly in: Drawer; readonly at: number }, m: Matrix): void {
    this.from ??= { in: where.in, at: where.at };
    const [x = 0, y = 0, w = 0, h = 0] = n;
    const points = op === "re" ? [x, y, x + w, y, x, y + h, x + w, y + h] : n;
    for (let k = 0; k + 1 < points.length; k += 2) {
      const [a, b] = [points[k] ?? 0, points[k + 1] ?? 0];
      this.xs.push(m[0] * a + m[2] * b + m[4]);
      this.ys.push(m[1] * a + m[3] * b + m[5]);
    }
  }
}

const same = (a: Drawer, b: Drawer): boolean => ("form" in a ? "form" in b && a.form === b.form : "stream" in b && a.stream === b.stream);
